#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037425339600676 直播场控运营工作流/监控直播商品转化（P1 meta_hit=true）
# 场景：棉朵BloomBaby 双11巅峰夜三平台高并发分钟级商品转化监控。
#   抖音S级/天猫A级/快手B级三场次，2025-11-11 20:00-23:59，分钟级720行。
#   分档目标判定 + 峰值时段转化断崖识别 + 商品级引流/转化/质量异常 + 大件结构性偏低区分。
# 产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json（数字自洽证据）。
# 自包含：全部数据内联+固定种子确定性生成；样式复用 tmp/package_template/xlsx_common.py。
import json, os, sys, random, math
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)
RNG = random.Random(20251111)

# ============================================================
# 常量：场次 / 商品 / 窗口 / 规则参数
# ============================================================
MONITOR_DATE = '2025-11-11'
MINUTES = 240                       # 20:00-23:59
PEAK_END_T = 120                    # t<120 为爆发期20:00-21:59
WINDOW_MIN = 15
WINDOW_N = MINUTES // WINDOW_MIN    # 16个讲解窗口

PLATFORMS = {
    'DY': dict(
        session='LIVE-DY-20251111-S1', platform='抖音', room='棉朵BloomBaby品牌主直播间',
        tier='S级大促巅峰场', scale=1100, aov=165, epv=2.3,
        target_peak=2400, target_close=2000,
        base_refund=0.016,
    ),
    'TM': dict(
        session='LIVE-TM-20251111-A1', platform='天猫', room='棉朵BloomBaby会员旗舰店直播间',
        tier='A级大促会员场', scale=680, aov=140, epv=2.2,
        target_peak=1800, target_close=1500,
        base_refund=0.018,
    ),
    'KS': dict(
        session='LIVE-KS-20251111-B1', platform='快手', room='棉朵BloomBaby分销矩阵直播间',
        tier='B级大促分销场', scale=420, aov=110, epv=2.1,
        target_peak=1200, target_close=900,
        base_refund=0.021,
    ),
}
PORDER = ['DY', 'TM', 'KS']

# (sku, 商品名, 品类, 直播价, 库存, 大件标记, 商品角色)
SKUS = [
    ('DB-NB01', '棉柔纸尿裤NB码96片', '纸尿裤', 89, 18000, '否', '引流复购款'),
    ('DB-L02', '棉柔纸尿裤L码72片', '纸尿裤', 109, 22000, '否', '主推爆款'),
    ('MF-A2', '婴幼儿配方奶粉2段800g', '奶粉', 269, 8500, '否', '会员高客单款'),
    ('FS-C01', '高铁米粉果泥组合', '辅食', 69, 15000, '否', '凑单走量款'),
    ('WS-W01', '婴儿洗护三件套', '洗护', 129, 10000, '否', '利润款'),
    ('TY-BL01', '安抚玩具礼盒', '玩具', 119, 9000, '否', '互动抽奖款'),
    ('CP-BT01', '恒温调奶器', '小家电', 399, 4500, '否', '场景解决方案款'),
    ('CP-FD01', '多功能辅食机', '小家电', 329, 3800, '否', '场景解决方案款'),
    ('OUT-C01', '便携出行妈咪包', '出行', 199, 7000, '否', '连带搭配款'),
    ('BB-MT01', '婴儿椰棕床垫', '大件', 899, 1200, '是', '大件形象款'),
    ('BB-ST01', '高景观婴儿车', '大件', 1299, 900, '是', '大件利润款'),
    ('BB-CS01', '儿童安全座椅', '大件', 1599, 800, '是', '大件安全款'),
]
SKU = {s[0]: dict(name=s[1], cat=s[2], price=s[3], stock=s[4], big=s[5], role=s[6]) for s in SKUS}

# 16个15min讲解窗口；三平台共用排期，便于横向对照。
WINDOW_SKUS = [
    ['DB-NB01', 'DB-L02', 'MF-A2', 'WS-W01'],
    ['DB-L02', 'MF-A2', 'FS-C01', 'CP-BT01'],
    ['DB-NB01', 'CP-FD01', 'TY-BL01', 'OUT-C01'],
    ['DB-L02', 'MF-A2', 'FS-C01', 'WS-W01'],
    ['BB-ST01', 'DB-L02', 'CP-BT01', 'TY-BL01'],
    ['MF-A2', 'FS-C01', 'OUT-C01', 'DB-NB01'],
    ['BB-CS01', 'DB-L02', 'WS-W01', 'CP-FD01'],
    ['BB-MT01', 'MF-A2', 'TY-BL01', 'OUT-C01'],
    ['DB-NB01', 'DB-L02', 'FS-C01', 'CP-BT01'],
    ['MF-A2', 'CP-FD01', 'WS-W01', 'TY-BL01'],
    ['BB-ST01', 'OUT-C01', 'DB-L02', 'FS-C01'],
    ['BB-CS01', 'CP-BT01', 'MF-A2', 'DB-NB01'],
    ['DB-L02', 'FS-C01', 'TY-BL01', 'OUT-C01'],
    ['CP-FD01', 'BB-MT01', 'WS-W01', 'DB-NB01'],
    ['MF-A2', 'DB-L02', 'CP-BT01', 'FS-C01'],
    ['DB-NB01', 'TY-BL01', 'OUT-C01', 'WS-W01'],
]
assert len(WINDOW_SKUS) == WINDOW_N

CAT_BASE = {
    '纸尿裤': dict(ctr=0.058, conv=0.125, refund=0.018),
    '奶粉':   dict(ctr=0.052, conv=0.102, refund=0.022),
    '辅食':   dict(ctr=0.060, conv=0.130, refund=0.020),
    '洗护':   dict(ctr=0.055, conv=0.115, refund=0.018),
    '玩具':   dict(ctr=0.057, conv=0.120, refund=0.015),
    '出行':   dict(ctr=0.050, conv=0.105, refund=0.020),
    '小家电': dict(ctr=0.048, conv=0.098, refund=0.025),
    '大件':   dict(ctr=0.038, conv=0.050, refund=0.030),
}
POS_EXPOSURE = [0.78, 0.65, 0.50, 0.37]
PLAT_CTR_FACTOR = {'DY': 1.00, 'TM': 0.96, 'KS': 0.92}
PLAT_CONV_FACTOR = {'DY': 1.00, 'TM': 0.97, 'KS': 0.94}


def minute_label(t):
    x = 20 * 60 + t
    return '%02d:%02d' % (x // 60, x % 60)


def window_label(w):
    start = (w - 1) * WINDOW_MIN
    end = start + WINDOW_MIN - 1
    return '%s-%s' % (minute_label(start), minute_label(end))


def phase_of_t(t):
    return '爆发期' if t < PEAK_END_T else '收官期'


def pct1(x):
    return '%.1f%%' % (x * 100)


def money(x):
    return round(float(x), 2)


def warn_level(ach):
    if ach < 0.90:
        return '红色预警'
    if ach < 1.00:
        return '黄色预警'
    return '达标'


# ============================================================
# 1. 生成分钟级场次转化台账（3平台×240分钟=720行）
# ============================================================
MINUTE_ROWS = []

def entries_base(scale, t):
    if t < 30:
        base = scale * (0.78 + 0.32 * t / 29)
    elif t < 90:
        base = scale * (1.10 + 0.04 * math.sin((t - 30) / 59 * math.pi * 2))
    elif t < 120:
        base = scale * (1.08 - 0.18 * (t - 90) / 29)
    elif t < 180:
        base = scale * (0.88 - 0.16 * (t - 120) / 59)
    else:
        base = scale * (0.70 - 0.20 * (t - 180) / 59)
    return int(round(base * (1 + RNG.uniform(-0.018, 0.018))))

for p in PORDER:
    cfg = PLATFORMS[p]
    for t in range(MINUTES):
        entries0 = entries_base(cfg['scale'], t)
        peak = t < PEAK_END_T
        if p == 'DY':
            ctr, conv = (0.060, 0.108) if peak else (0.055, 0.0965)
        elif p == 'TM':
            ctr, conv = (0.052, 0.102) if peak else (0.049, 0.092)
        else:
            ctr, conv = (0.050, 0.112) if peak else (0.046, 0.096)
        ctr_mult = conv_mult = traffic_factor = 1.0
        tag = '正常'
        # 高并发峰值异常1：抖音21:34-21:44 叠加券链路失效，流量稳定但转化下跌。
        if p == 'DY' and 94 <= t <= 104:
            ctr_mult, conv_mult = 0.76, 0.45
            tag = '转化复核-券链路'
        # 高并发峰值异常2：天猫20:41-20:49 跨店满减口径错误，流量稳定但转化下跌。
        if p == 'TM' and 41 <= t <= 49:
            ctr_mult, conv_mult = 0.80, 0.50
            tag = '转化复核-满减口径'
        # 排除项：快手21:05-21:07 扶持包切换导致流量下降，不作为商品转化断崖。
        if p == 'KS' and 65 <= t <= 67:
            traffic_factor, ctr_mult, conv_mult = 0.74, 0.90, 0.65
            tag = '流量切换复核'
        entries = int(round(entries0 * traffic_factor))
        exposure = int(round(entries * cfg['epv'] * (1 + RNG.uniform(-0.015, 0.015))))
        clicks = int(round(exposure * ctr * ctr_mult * (1 + RNG.uniform(-0.010, 0.010))))
        orders = int(round(clicks * conv * conv_mult * (1 + RNG.uniform(-0.012, 0.012))))
        gmv = money(orders * cfg['aov'])
        # 分钟退款金额：常规低水位，收官期小家电/辅食价保咨询带来三段局部升高。
        refund_rate = cfg['base_refund'] * (1 + RNG.uniform(-0.06, 0.06))
        if p == 'DY' and 135 <= t <= 149:
            refund_rate = 0.048
        elif p == 'TM' and 130 <= t <= 144:
            refund_rate = 0.052
        elif p == 'KS' and 135 <= t <= 149:
            refund_rate = 0.068
        refund = money(gmv * refund_rate)
        avg_online = int(round(entries * 8.5 * (1 + RNG.uniform(-0.020, 0.020))))
        peak_online = int(round(avg_online * (1.16 + RNG.uniform(0, 0.06))))
        MINUTE_ROWS.append(dict(
            plat=p, session=cfg['session'], platform=cfg['platform'], room=cfg['room'],
            tier=cfg['tier'], t=t, time=minute_label(t), phase=phase_of_t(t),
            entries=entries, avg_online=avg_online, peak_online=peak_online,
            exposure=exposure, clicks=clicks, orders=orders, gmv=gmv, refund=refund,
            tag=tag,
        ))

assert len(MINUTE_ROWS) == len(PORDER) * MINUTES == 720

# ============================================================
# 2. 分钟级指标、分档目标与峰值异常检测
# ============================================================
def rows_of_plat(p):
    return [r for r in MINUTE_ROWS if r['plat'] == p]


def agg_rows(rows):
    e = sum(r['entries'] for r in rows)
    g = sum(r['gmv'] for r in rows)
    o = sum(r['orders'] for r in rows)
    ex = sum(r['exposure'] for r in rows)
    c = sum(r['clicks'] for r in rows)
    rf = sum(r['refund'] for r in rows)
    return dict(entries=e, gmv=money(g), orders=o, exposure=ex, clicks=c, refund=money(rf),
                gpm=(g / e * 1000 if e else 0), ctr=(c / ex if ex else 0),
                conv=(o / c if c else 0), refund_rate=(rf / g if g else 0))

PHASE_STATS = []
SESSION_STATS = []
for p in PORDER:
    cfg = PLATFORMS[p]
    rows = rows_of_plat(p)
    parts = []
    for phase, target, sl in [
        ('爆发期', cfg['target_peak'], rows[:PEAK_END_T]),
        ('收官期', cfg['target_close'], rows[PEAK_END_T:]),
    ]:
        a = agg_rows(sl)
        ach = a['gpm'] / target
        rec = dict(plat=p, session=cfg['session'], platform=cfg['platform'], tier=cfg['tier'],
                   phase=phase, target=target, ach=ach, level=warn_level(ach), **a)
        PHASE_STATS.append(rec)
        parts.append((phase, target, a))
    all_a = agg_rows(rows)
    ep = parts[0][2]['entries']
    ec = parts[1][2]['entries']
    weighted_target = (cfg['target_peak'] * ep + cfg['target_close'] * ec) / (ep + ec)
    ach = all_a['gpm'] / weighted_target
    SESSION_STATS.append(dict(plat=p, session=cfg['session'], platform=cfg['platform'],
                              tier=cfg['tier'], target=weighted_target, ach=ach,
                              level=warn_level(ach), **all_a))


def detect_minute_events(rows):
    """DCP-05：单分钟GPM较前15分钟均值下跌>=35%，进入人次波动±10%以内；连续>=3分钟合并。"""
    infos = []
    for i in range(15, PEAK_END_T):
        cur = rows[i]
        prev = rows[i - 15:i]
        base_gpm = sum(x['gmv'] for x in prev) / sum(x['entries'] for x in prev) * 1000
        minute_gpm = cur['gmv'] / cur['entries'] * 1000 if cur['entries'] else 0
        base_entries = sum(x['entries'] for x in prev) / 15
        entry_ratio = cur['entries'] / base_entries if base_entries else 0
        gpm_ratio = minute_gpm / base_gpm if base_gpm else 0
        if gpm_ratio <= 0.65:
            infos.append(dict(i=i, time=cur['time'], gpm_ratio=gpm_ratio,
                              entry_ratio=entry_ratio, minute_gpm=minute_gpm,
                              base_gpm=base_gpm,
                              stable=(0.90 <= entry_ratio <= 1.10)))
    def groups_of(items):
        groups = []
        for x in items:
            if groups and x['i'] == groups[-1][-1]['i'] + 1:
                groups[-1].append(x)
            else:
                groups.append([x])
        return [g for g in groups if len(g) >= 3]
    events = []
    for g in groups_of([x for x in infos if x['stable']]):
        start, end = g[0]['i'], g[-1]['i']
        anchor = rows[start - 15:start]
        anchor_gpv = sum(x['gmv'] for x in anchor) / sum(x['entries'] for x in anchor)
        ev_rows = rows[start:end + 1]
        actual_gmv = sum(x['gmv'] for x in ev_rows)
        actual_entries = sum(x['entries'] for x in ev_rows)
        expected_gmv = anchor_gpv * actual_entries
        events.append(dict(
            start_t=start, end_t=end, start=minute_label(start), end=minute_label(end),
            minutes=end - start + 1,
            max_drop=1 - min(x['gpm_ratio'] for x in g),
            avg_drop=1 - sum(x['gpm_ratio'] for x in g) / len(g),
            entry_min=min(x['entry_ratio'] for x in g), entry_max=max(x['entry_ratio'] for x in g),
            minute_gpm_min=min(x['minute_gpm'] for x in g),
            base_gpm_first=g[0]['base_gpm'],
            actual_gmv=money(actual_gmv), expected_gmv=money(expected_gmv),
            loss_gmv=money(expected_gmv - actual_gmv),
        ))
    exclusions = []
    for g in groups_of([x for x in infos if not x['stable']]):
        start, end = g[0]['i'], g[-1]['i']
        exclusions.append(dict(
            start_t=start, end_t=end, start=minute_label(start), end=minute_label(end),
            minutes=end - start + 1,
            max_drop=1 - min(x['gpm_ratio'] for x in g),
            entry_min=min(x['entry_ratio'] for x in g), entry_max=max(x['entry_ratio'] for x in g),
        ))
    return events, exclusions

CLIFF_EVENTS = []
TRAFFIC_EXCLUSIONS = []
for p in PORDER:
    evs, exs = detect_minute_events(rows_of_plat(p))
    for e in evs:
        e['plat'] = p
        e['platform'] = PLATFORMS[p]['platform']
        e['session'] = PLATFORMS[p]['session']
        e['cause'] = ('叠加券链路失效，商品卡券后价未更新' if p == 'DY'
                      else '跨店满减门槛口径错误，结算页与直播口径不一致')
        CLIFF_EVENTS.append(e)
    for e in exs:
        e['plat'] = p
        e['platform'] = PLATFORMS[p]['platform']
        e['session'] = PLATFORMS[p]['session']
        e['cause'] = '分销流量扶持包切换，进入人次低于前15分钟均值26%左右，按DCP-05排除'
        TRAFFIC_EXCLUSIONS.append(e)

# ============================================================
# 3. 商品讲解窗口转化明细（3平台×16窗口×4SKU=192行）
# ============================================================
PRODUCT_ROWS = []

def window_entries(p, w):
    rows = rows_of_plat(p)[(w - 1) * WINDOW_MIN:w * WINDOW_MIN]
    return sum(r['entries'] for r in rows)

for p in PORDER:
    for w, skus in enumerate(WINDOW_SKUS, 1):
        we = window_entries(p, w)
        for pos, sku in enumerate(skus):
            s = SKU[sku]
            cb = CAT_BASE[s['cat']]
            # 商品明细是重点讲解SKU子集：非大件曝光按32%覆盖生成，大件保留专场讲解曝光。
            # 这样既能为SKU级异常提供基数，又不会使重点SKU汇总超过附件01的场次总量。
            factor = POS_EXPOSURE[pos] * (0.78 if s['big'] == '是' else 0.32)
            exposure = max(500, int(round(we * factor * (1 + RNG.uniform(-0.025, 0.025)))))
            ctr = cb['ctr'] * PLAT_CTR_FACTOR[p] * (1 + RNG.uniform(-0.020, 0.020))
            clicks = max(20, int(round(exposure * ctr)))
            conv = cb['conv'] * PLAT_CONV_FACTOR[p] * (1 + RNG.uniform(-0.020, 0.020))
            orders = max(1, int(round(clicks * conv)))
            refund_rate = cb['refund'] * (1 + RNG.uniform(-0.06, 0.06))
            PRODUCT_ROWS.append(dict(
                plat=p, session=PLATFORMS[p]['session'], platform=PLATFORMS[p]['platform'],
                tier=PLATFORMS[p]['tier'], window=w, window_label=window_label(w),
                phase='爆发期' if w <= 8 else '收官期', sku=sku, name=s['name'], cat=s['cat'],
                price=s['price'], big=s['big'], role=s['role'], exposure=exposure,
                clicks=clicks, orders=orders, gmv=money(orders * s['price']),
                refund_rate=refund_rate, refund=money(orders * s['price'] * refund_rate),
            ))

ROW_KEY = {(r['plat'], r['window'], r['sku']): r for r in PRODUCT_ROWS}

def override_product(p, w, sku, exposure, clicks, orders, refund_rate):
    r = ROW_KEY[(p, w, sku)]
    r['exposure'] = exposure
    r['clicks'] = clicks
    r['orders'] = orders
    r['gmv'] = money(orders * r['price'])
    r['refund_rate'] = refund_rate
    r['refund'] = money(r['gmv'] * refund_rate)

# 引流异常3条：曝光充足但CTR<3.0%。
override_product('DY', 2, 'DB-L02', 17920, 502, 63, 0.019)   # CTR=2.80%
override_product('DY', 4, 'DB-L02', 19080, 553, 68, 0.021)   # CTR=2.90%
override_product('TM', 3, 'DB-NB01', 10240, 287, 35, 0.020)  # CTR=2.80%
# 转化异常3条：非大件、点击基数充足、转化率<8.0%。
override_product('TM', 3, 'CP-FD01', 9300, 434, 32, 0.025)   # 转化率7.37%
override_product('DY', 7, 'CP-FD01', 11200, 448, 34, 0.030)  # 转化率7.59%
override_product('KS', 6, 'FS-C01', 5200, 255, 19, 0.020)    # 转化率7.45%
# 质量/退款异常3条：GMV>=5000且退款率>6.0%。
override_product('KS', 10, 'CP-FD01', 5300, 260, 30, 0.090)  # 退款率9.00%
override_product('TM', 9, 'CP-BT01', 4800, 240, 22, 0.070)   # 退款率7.00%
override_product('DY', 10, 'CP-FD01', 8200, 380, 31, 0.065)  # 退款率6.50%，转化率8.16%列观测
# 边界观测项2条。
override_product('KS', 9, 'DB-NB01', 5200, 172, 22, 0.018)   # CTR=3.31%观测
override_product('DY', 5, 'CP-BT01', 9800, 392, 34, 0.024)   # 转化率8.67%观测

for r in PRODUCT_ROWS:
    r['ctr'] = r['clicks'] / r['exposure']
    r['conv'] = r['orders'] / r['clicks']
    r['refund_rate_calc'] = r['refund'] / r['gmv'] if r['gmv'] else 0
    flags = []
    if r['ctr'] < 0.030 and r['exposure'] >= 8000:
        flags.append('引流异常')
    elif 0.030 <= r['ctr'] < 0.035 and r['exposure'] >= 5000:
        flags.append('引流观测')
    if r['big'] == '是' and r['clicks'] >= 100 and 0.040 <= r['conv'] < 0.080:
        flags.append('大件结构性偏低')
    elif r['conv'] < 0.080 and r['clicks'] >= 200:
        flags.append('转化异常')
    elif 0.080 <= r['conv'] < 0.088 and r['clicks'] >= 200:
        flags.append('转化观测')
    if r['refund_rate_calc'] > 0.060 and r['gmv'] >= 5000:
        flags.append('质量异常')
    elif 0.050 < r['refund_rate_calc'] <= 0.060 and r['gmv'] >= 5000:
        flags.append('质量观测')
    r['judge'] = '；'.join(flags) if flags else '正常'

ANOM_TRAFFIC = [r for r in PRODUCT_ROWS if '引流异常' in r['judge']]
ANOM_CONV = [r for r in PRODUCT_ROWS if '转化异常' in r['judge']]
ANOM_QUALITY = [r for r in PRODUCT_ROWS if '质量异常' in r['judge']]
STRUCT_BIG = [r for r in PRODUCT_ROWS if '大件结构性偏低' in r['judge']]
OBS_TRAFFIC = [r for r in PRODUCT_ROWS if '引流观测' in r['judge']]
OBS_CONV = [r for r in PRODUCT_ROWS if '转化观测' in r['judge']]
OBS_QUALITY = [r for r in PRODUCT_ROWS if '质量观测' in r['judge']]

print('minute rows=%d product rows=%d' % (len(MINUTE_ROWS), len(PRODUCT_ROWS)))
print('phase stats:')
for x in PHASE_STATS:
    print(' ', x['plat'], x['phase'], 'GPM=%.1f target=%s ach=%.1f%% %s' %
          (x['gpm'], x['target'], x['ach'] * 100, x['level']))
print('session stats:')
for x in SESSION_STATS:
    print(' ', x['plat'], 'GPM=%.1f target=%.1f ach=%.1f%% %s' %
          (x['gpm'], x['target'], x['ach'] * 100, x['level']))
print('cliffs:', [(e['platform'], e['start'], e['end'], round(e['max_drop'] * 100, 1), e['loss_gmv']) for e in CLIFF_EVENTS])
print('traffic exclusions:', [(e['platform'], e['start'], e['end'], round(e['max_drop'] * 100, 1), round(e['entry_min'], 3)) for e in TRAFFIC_EXCLUSIONS])
print('product anomalies traffic/conv/quality=%d/%d/%d structural=%d obs=%d/%d/%d' %
      (len(ANOM_TRAFFIC), len(ANOM_CONV), len(ANOM_QUALITY), len(STRUCT_BIG),
       len(OBS_TRAFFIC), len(OBS_CONV), len(OBS_QUALITY)))

# ============================================================
# 4. 关键断言：场景判定数字落预期
# ============================================================
assert len(CLIFF_EVENTS) == 2
assert {(e['plat'], e['start'], e['end']) for e in CLIFF_EVENTS} == {
    ('DY', '21:34', '21:44'), ('TM', '20:41', '20:49')}
assert len(TRAFFIC_EXCLUSIONS) == 1
assert (TRAFFIC_EXCLUSIONS[0]['plat'], TRAFFIC_EXCLUSIONS[0]['start'], TRAFFIC_EXCLUSIONS[0]['end']) == ('KS', '21:05', '21:07')
assert len(ANOM_TRAFFIC) == 3
assert len(ANOM_CONV) == 3
assert len(ANOM_QUALITY) == 3
assert len(STRUCT_BIG) == 17
assert len(OBS_TRAFFIC) == 1
assert len(OBS_CONV) == 2
assert len(OBS_QUALITY) == 0
ps = {(x['plat'], x['phase']): x for x in PHASE_STATS}
assert ps[('DY', '爆发期')]['level'] == '黄色预警'
assert ps[('DY', '收官期')]['level'] == '达标'
assert ps[('TM', '爆发期')]['level'] == '红色预警'
assert ps[('TM', '收官期')]['level'] == '黄色预警'
assert ps[('KS', '爆发期')]['level'] == '达标'
assert ps[('KS', '收官期')]['level'] == '达标'
assert all(e['entry_min'] >= 0.90 and e['entry_max'] <= 1.10 for e in CLIFF_EVENTS)
assert TRAFFIC_EXCLUSIONS[0]['entry_min'] < 0.90
print('=== 全部断言通过 ===')

# ============================================================
# 附件01 双11巅峰夜分钟级转化台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分钟级转化台账'
write_title(ws, '棉朵BloomBaby · 附件01 双11巅峰夜分钟级商品转化台账（2025-11-11，%d行=3场次×240分钟）' % len(MINUTE_ROWS), 14)
ws.append([])
hdr = ['场次ID', '平台', '场次档位', '时间', '时段', '进入人次', '平均在线', '峰值在线',
       '商品曝光', '商品点击', '订单数', 'GMV(元)', '退款金额(元)', '分钟GPM(元/千人次)', '分钟标记']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in MINUTE_ROWS:
    gpm = r['gmv'] / r['entries'] * 1000 if r['entries'] else 0
    ws.append([r['session'], r['platform'], r['tier'], r['time'], r['phase'], r['entries'],
               r['avg_online'], r['peak_online'], r['exposure'], r['clicks'], r['orders'],
               r['gmv'], r['refund'], round(gpm, 1), r['tag']])
autowidth(ws, [20, 8, 15, 9, 9, 10, 10, 10, 10, 10, 9, 11, 13, 17, 18])
wrap_all(ws, 4)

ws2 = wb.create_sheet('场次阶段汇总')
ws2.append(['场次ID', '平台', '场次档位', '阶段', '进入人次', 'GMV(元)', '订单数', 'GPM', '目标GPM', '达成率', '预警档', 'CTR', '转化率', '退款率'])
style_header(ws2, 1, 14)
for x in PHASE_STATS:
    ws2.append([x['session'], x['platform'], x['tier'], x['phase'], x['entries'], x['gmv'], x['orders'],
                round(x['gpm'], 1), x['target'], pct1(x['ach']), x['level'], pct1(x['ctr']),
                pct1(x['conv']), pct1(x['refund_rate'])])
for x in SESSION_STATS:
    ws2.append([x['session'], x['platform'], x['tier'], '全场', x['entries'], x['gmv'], x['orders'],
                round(x['gpm'], 1), round(x['target'], 1), pct1(x['ach']), x['level'], pct1(x['ctr']),
                pct1(x['conv']), pct1(x['refund_rate'])])
autowidth(ws2, [20, 8, 15, 9, 11, 12, 9, 9, 10, 9, 10, 9, 9, 9])
wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['口径项', '内容'])
style_header(ws3, 1, 2)
for a, b in [
    ('监控窗口', '2025-11-11 20:00-23:59，共240分钟；20:00-21:59为爆发期，22:00-23:59为收官期'),
    ('GPM', 'GMV÷进入人次×1000；GMV未扣退款，人民币元'),
    ('CTR', '商品点击÷商品曝光；转化率=订单数÷商品点击；退款率=退款金额÷GMV'),
    ('分钟标记', '转化复核=值守系统记录的券/满减链路复核分钟；流量切换复核=流量侧扰动分钟；最终判定须按附件05 DCP-05复核'),
    ('分档目标', 'S级抖音爆发期2400/收官期2000；A级天猫1800/1500；B级快手1200/900，详见附件03'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 112])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_双11巅峰夜分钟级转化台账.xlsx'))
print('att01 done')

# ============================================================
# 附件02 双11巅峰夜商品讲解窗口明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '商品窗口明细'
write_title(ws, '棉朵BloomBaby · 附件02 双11巅峰夜商品讲解窗口转化明细（%d行=3场次×16窗口×4SKU）' % len(PRODUCT_ROWS), 18)
ws.append([])
hdr = ['场次ID', '平台', '窗口', '阶段', 'SKU', '商品名', '品类', '直播价(元)', '大件标记',
       '曝光', '点击', 'CTR', '订单数', '转化率', 'GMV(元)', '退款金额(元)', '退款率', '规则判定']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in PRODUCT_ROWS:
    ws.append([r['session'], r['platform'], r['window_label'], r['phase'], r['sku'], r['name'], r['cat'],
               r['price'], r['big'], r['exposure'], r['clicks'], pct1(r['ctr']), r['orders'],
               pct1(r['conv']), r['gmv'], r['refund'], pct1(r['refund_rate_calc']), r['judge']])
autowidth(ws, [20, 8, 13, 9, 10, 22, 9, 11, 9, 9, 8, 8, 8, 9, 11, 12, 9, 24])
wrap_all(ws, 4)

ws2 = wb.create_sheet('异常与观测清单')
ws2.append(['类型', '平台', '窗口', 'SKU', '商品名', '曝光', '点击', 'CTR', '订单数', '转化率', 'GMV', '退款率', '判定说明'])
style_header(ws2, 1, 13)
for typ, rows in [
    ('引流异常', ANOM_TRAFFIC), ('转化异常', ANOM_CONV), ('质量异常', ANOM_QUALITY),
    ('大件结构性偏低', STRUCT_BIG), ('引流观测', OBS_TRAFFIC), ('转化观测', OBS_CONV),
]:
    for r in rows:
        ws2.append([typ, r['platform'], r['window_label'], r['sku'], r['name'], r['exposure'], r['clicks'],
                    pct1(r['ctr']), r['orders'], pct1(r['conv']), r['gmv'], pct1(r['refund_rate_calc']), r['judge']])
autowidth(ws2, [14, 8, 13, 10, 22, 9, 8, 8, 8, 9, 11, 9, 30])
wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['口径项', '内容'])
style_header(ws3, 1, 2)
for a, b in [
    ('覆盖范围', '三平台16个15分钟讲解窗口，每窗口4个重点讲解SKU，共192行；本表用于商品级异常识别，不作为场次GPM总量表'),
    ('CTR', '点击÷曝光；DCP-06：CTR<3.0%且曝光≥8,000判引流异常；3.0%-3.5%且曝光≥5,000列引流观测'),
    ('转化率', '订单数÷点击；DCP-07：转化率<8.0%且点击≥200判转化异常；8.0%-8.8%列观测'),
    ('大件区分', '直播价≥500元为大件；大件转化率4.0%-8.0%且点击≥100列结构性偏低，不按异常偏低处置'),
    ('退款率', '退款金额÷GMV；DCP-08：退款率>6.0%且GMV≥5,000判质量异常'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 112])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_双11巅峰夜商品讲解窗口明细.xlsx'))
print('att02 done')

# ============================================================
# 附件03 大促场次分档目标与排期
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分档目标'
write_title(ws, '棉朵BloomBaby · 附件03 双11大促场次分档目标与峰值排期', 10)
ws.append([])
hdr = ['场次ID', '平台', '直播间', '场次档位', '阶段', '时间', '目标GPM(元/千人次)', '黄色预警线', '红色预警线', '目标设定依据']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for p in PORDER:
    cfg = PLATFORMS[p]
    for phase, span, target, basis in [
        ('爆发期', '20:00-21:59', cfg['target_peak'], '按近30天同级别大促峰值GPM均值上浮15%并叠加平台流量扶持目标'),
        ('收官期', '22:00-23:59', cfg['target_close'], '按爆发期目标的75%-83%设定，考虑尾波流量衰减与最后2小时逼单效率'),
    ]:
        ws2target = target
        ws.append([cfg['session'], cfg['platform'], cfg['room'], cfg['tier'], phase, span,
                   ws2target, '达成率<100%且>=90%', '达成率<90%', basis])
autowidth(ws, [20, 8, 28, 15, 9, 13, 17, 18, 14, 70])
wrap_all(ws, 4)

ws2 = wb.create_sheet('窗口排期与值守重点')
ws2.append(['窗口', '阶段', '讲解SKU顺序', '值守重点'])
style_header(ws2, 1, 4)
for w, skus in enumerate(WINDOW_SKUS, 1):
    note = '峰值拉新+爆款承接' if w <= 8 else '收官逼单+价保答疑'
    if w in (3, 7):
        note += '；券链路重点复核窗口'
    if w == 10:
        note += '；小家电价保咨询重点窗口'
    ws2.append([window_label(w), '爆发期' if w <= 8 else '收官期', ' → '.join(skus), note])
autowidth(ws2, [13, 9, 48, 48])
wrap_all(ws2, 2)

ws3 = wb.create_sheet('值守日志摘要')
ws3.append(['时间', '平台', '日志类型', '摘要'])
style_header(ws3, 1, 4)
for r in [
    ['20:41-20:49', '天猫', '满减口径复核', '跨店满减门槛在结算页与直播口播口径不一致，客服集中反馈；流量进入人次未出现同步下滑'],
    ['21:05-21:07', '快手', '流量切换复核', '分销流量扶持包切换，进入人次较前15分钟均值下降约26%，伴随后端转化效率读数下降'],
    ['21:34-21:44', '抖音', '券链路复核', '叠加券链路失效，商品卡券后价未更新；进入人次保持稳定'],
    ['22:15-22:29', '三平台', '价保咨询高峰', '小家电与辅食类目价保/赠品咨询集中，退款金额局部升高'],
]:
    ws3.append(r)
autowidth(ws3, [15, 8, 16, 96])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_大促场次分档目标与排期.xlsx'))
print('att03 done')

# ============================================================
# 附件04 商品池价格库存与讲解排期
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '商品池档案'
write_title(ws, '棉朵BloomBaby · 附件04 双11巅峰夜商品池价格库存与讲解排期（12个SKU）', 10)
ws.append([])
hdr = ['SKU', '商品名', '品类', '直播价(元)', '双11库存', '大件标记', '商品角色', '价保口径', '合规标签']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    sku, name, cat, price, stock, big, role = s
    if cat == '奶粉':
        comp = '新国标注册；配方食品广告合规'
    elif cat == '大件':
        comp = '3C/安全认证；大件运费与安装说明'
    elif cat in ('纸尿裤', '洗护'):
        comp = '婴幼儿用品执行标准；成分/尺码说明'
    else:
        comp = '常规电商合规标签齐备'
    ws2v = '30天价保；赠品不折现' if cat in ('小家电', '大件') else '30天价保'
    ws.append([sku, name, cat, price, stock, big, role, ws2v, comp])
autowidth(ws, [10, 22, 9, 11, 10, 9, 18, 24, 42])
wrap_all(ws, 4)

ws2 = wb.create_sheet('讲解排期')
ws2.append(['窗口', '顺序', 'SKU', '商品名', '商品角色', '大件标记'])
style_header(ws2, 1, 6)
for w, skus in enumerate(WINDOW_SKUS, 1):
    for pos, sku in enumerate(skus, 1):
        ws2.append([window_label(w), pos, sku, SKU[sku]['name'], SKU[sku]['role'], SKU[sku]['big']])
autowidth(ws2, [13, 7, 10, 22, 18, 9])
wrap_all(ws2, 2)

ws3 = wb.create_sheet('大件判定说明')
ws3.append(['项目', '内容'])
style_header(ws3, 1, 2)
for a, b in [
    ('大件判定线', '直播价≥500元：BB-MT01/BB-ST01/BB-CS01三款'),
    ('结构性偏低', '大件客单价高、决策链长，转化率4.0%-8.0%且退款率未超阈值时列结构性观察，不与奶粉/辅食/纸尿裤的异常偏低同等处置'),
    ('库存约束', '大件库存800-1,200件，峰值窗口须控制超卖；耗材库存充足，异常优先级主要看CTR/转化/退款'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_商品池价格库存与讲解排期.xlsx'))
print('att04 done')

# ============================================================
# 附件05 双11商品转化监控规则与峰值异常判定（DCP-01~10）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '监控规则'
write_title(ws, '棉朵BloomBaby · 附件05 双11商品转化监控规则与峰值异常判定（DCP-01~10）', 4)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in [
    ['DCP-01', '核心指标口径', 'CTR=商品点击÷商品曝光；转化率=订单数÷商品点击；GPM=GMV÷进入人次×1000；退款率=退款金额÷GMV', 'GMV未扣退款，人民币元；百分比保留1位小数'],
    ['DCP-02', '监控范围', '2025-11-11 20:00-23:59；抖音S级/天猫A级/快手B级三场次；分钟级720行', '20:00-21:59为爆发期，22:00-23:59为收官期'],
    ['DCP-03', '场次类型分档目标', 'S级抖音：爆发期2400/收官期2000；A级天猫：1800/1500；B级快手：1200/900', '全场目标=两个阶段目标按进入人次加权'],
    ['DCP-04', 'GPM预警档', '达成率=实际GPM÷目标GPM；≥100%达标，90%-<100%黄色预警，<90%红色预警', '分阶段与全场均须判定'],
    ['DCP-05', '分钟级转化断崖', '峰值时段内，单分钟GPM≤前15分钟平均GPM×65%，且进入人次为前15分钟均值的90%-110%；连续≥3分钟合并为事件', '若进入人次波动超出±10%，列流量扰动排除项，不判商品转化断崖'],
    ['DCP-06', '商品引流异常', '15分钟窗口内CTR<3.0%且曝光≥8,000', 'CTR 3.0%-3.5%且曝光≥5,000列引流观测'],
    ['DCP-07', '商品转化异常与大件区分', '15分钟窗口内转化率<8.0%且点击≥200判转化异常；8.0%-8.8%列观测；直播价≥500元大件转化率4.0%-8.0%且点击≥100列结构性偏低', '结构性偏低不按异常偏低处置，但须单列观察'],
    ['DCP-08', '商品质量/退款异常', '15分钟窗口内退款率>6.0%且GMV≥5,000判质量异常；5.0%-6.0%列质量观测', '商品级与场次级退款口径分开表述'],
    ['DCP-09', '处置路径', '引流异常→核查主图/利益点/排品；转化异常→核查券链路/价格锚点/讲解脚本；质量异常→核查价保/赠品/客服工单；分钟断崖→3分钟内核查券价链路与链接状态', '处置建议须对应异常类型并带责任方'],
    ['DCP-10', '输出要求', '报告须覆盖分钟GPM、分档目标、峰值事件、商品级异常、结构性区分、边界观测、处置建议', '全部数字可由附件01-05独立复算'],
]:
    ws.append(r)
autowidth(ws, [10, 18, 82, 58])
wrap_all(ws, 4)

ws2 = wb.create_sheet('目标与阈值速查')
ws2.append(['项目', '阈值'])
style_header(ws2, 1, 2)
for a, b in [
    ['S级抖音目标GPM', '爆发期2400；收官期2000'],
    ['A级天猫目标GPM', '爆发期1800；收官期1500'],
    ['B级快手目标GPM', '爆发期1200；收官期900'],
    ['分钟转化断崖', '分钟GPM≤前15分钟均值65%，进入人次90%-110%，连续≥3分钟'],
    ['引流异常', 'CTR<3.0%且曝光≥8,000'],
    ['转化异常', '转化率<8.0%且点击≥200'],
    ['质量异常', '退款率>6.0%且GMV≥5,000'],
    ['大件结构性偏低', '直播价≥500元且转化率4.0%-8.0%且点击≥100'],
]:
    ws2.append([a, b])
autowidth(ws2, [20, 88])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_双11商品转化监控规则与峰值异常判定.xlsx'))
print('att05 done')

# ============================================================
# deliverable《双11巅峰夜直播商品转化监控报告（2025-11-11）.xlsx》（6 sheets）
# ============================================================
TOTAL_GMV = sum(x['gmv'] for x in SESSION_STATS)
TOTAL_ENTRIES = sum(x['entries'] for x in SESSION_STATS)
TOTAL_ORDERS = sum(x['orders'] for x in SESSION_STATS)
TOTAL_REFUND = sum(x['refund'] for x in SESSION_STATS)
TOTAL_EXPOSURE = sum(x['exposure'] for x in SESSION_STATS)
TOTAL_CLICKS = sum(x['clicks'] for x in SESSION_STATS)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = '监控总览'
write_title(ws, '棉朵BloomBaby · 双11巅峰夜直播商品转化监控报告（2025-11-11）· 监控总览', 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注'])
style_header(ws, ws.max_row, 4)
red_cnt = sum(1 for x in PHASE_STATS if x['level'] == '红色预警')
yellow_cnt = sum(1 for x in PHASE_STATS if x['level'] == '黄色预警')
green_cnt = sum(1 for x in PHASE_STATS if x['level'] == '达标')
for r in [
    ['监控对象', '抖音/天猫/快手3场双11大促直播，20:00-23:59共720个分钟监控单元；商品窗口明细192行', '附件01/02+DCP-02', '爆发期20:00-21:59，收官期22:00-23:59'],
    ['分档目标判定', '阶段GPM：达标%d段、黄色预警%d段、红色预警%d段；红色=天猫爆发期%.1f%%' % (green_cnt, yellow_cnt, red_cnt, ps[('TM', '爆发期')]['ach'] * 100), '附件01阶段汇总+DCP-03/04', '抖音爆发期黄色，天猫收官期黄色，快手两阶段达标'],
    ['分钟级峰值异常', '识别商品转化断崖2起：抖音21:34-21:44、天猫20:41-20:49；快手21:05-21:07为流量扰动排除项', 'DCP-05', '两起断崖进入人次波动均在±10%以内'],
    ['商品级异常', '引流异常%d条、转化异常%d条、质量异常%d条；大件结构性偏低%d条单列观察' % (len(ANOM_TRAFFIC), len(ANOM_CONV), len(ANOM_QUALITY), len(STRUCT_BIG)), '附件02+DCP-06/07/08', '边界观测：引流1条、转化2条'],
    ['全场量化汇总', 'GMV合计%s元、进入人次%s、订单%s单、退款金额%s元' % (format(TOTAL_GMV, ',.2f'), format(TOTAL_ENTRIES, ','), format(TOTAL_ORDERS, ','), format(TOTAL_REFUND, ',.2f')), '附件01聚合', '商品明细用于异常定位，不作为全场GMV总量表'],
    ['监控结论', '双11峰值承接分化：快手达成分档目标，抖音受券链路影响峰值黄色，天猫爆发期红色；须优先复盘券/满减链路与小家电价保退款', 'DCP-09', '报告供11-12返场排品与大促应急SOP复盘'],
]:
    ws.append(r)
autowidth(ws, [16, 76, 30, 52])
wrap_all(ws, 4)

ws = wb.create_sheet('分钟GPM与峰值异常')
write_title(ws, '报告 · 分钟级转化断崖事件与流量扰动排除（DCP-05）', 11)
ws.append([])
hdr = ['事件类型', '平台', '时段', '持续分钟', '最大GPM跌幅', '平均GPM跌幅', '进入人次波动', '实际GMV', '基准预期GMV', 'GMV损失估算', '归因/判定']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for e in CLIFF_EVENTS:
    ws.append(['商品转化断崖', e['platform'], '%s-%s' % (e['start'], e['end']), e['minutes'],
               pct1(e['max_drop']), pct1(e['avg_drop']), '%.1f%%~%.1f%%' % (e['entry_min'] * 100, e['entry_max'] * 100),
               e['actual_gmv'], e['expected_gmv'], e['loss_gmv'], e['cause']])
for e in TRAFFIC_EXCLUSIONS:
    ws.append(['流量扰动排除', e['platform'], '%s-%s' % (e['start'], e['end']), e['minutes'],
               pct1(e['max_drop']), '—', '%.1f%%~%.1f%%' % (e['entry_min'] * 100, e['entry_max'] * 100),
               '—', '—', '—', e['cause']])
autowidth(ws, [14, 8, 13, 10, 13, 13, 18, 12, 14, 13, 58])
wrap_all(ws, 4)

ws = wb.create_sheet('场次分档达成')
write_title(ws, '报告 · 场次类型分档目标判定（DCP-03/04）', 12)
ws.append([])
hdr = ['场次ID', '平台', '场次档位', '阶段', '进入人次', 'GMV(元)', '订单数', '实际GPM', '目标GPM', '达成率', '预警档', '退款率']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for x in PHASE_STATS:
    ws.append([x['session'], x['platform'], x['tier'], x['phase'], x['entries'], x['gmv'], x['orders'],
               round(x['gpm'], 1), x['target'], pct1(x['ach']), x['level'], pct1(x['refund_rate'])])
for x in SESSION_STATS:
    ws.append([x['session'], x['platform'], x['tier'], '全场加权', x['entries'], x['gmv'], x['orders'],
               round(x['gpm'], 1), round(x['target'], 1), pct1(x['ach']), x['level'], pct1(x['refund_rate'])])
autowidth(ws, [20, 8, 15, 10, 11, 12, 9, 10, 10, 9, 10, 9])
wrap_all(ws, 4)

ws = wb.create_sheet('商品明细判定')
write_title(ws, '报告 · 商品讲解窗口明细判定（192行）', 15)
ws.append([])
hdr = ['平台', '窗口', 'SKU', '商品名', '大件', '曝光', '点击', 'CTR', '订单', '转化率', 'GMV', '退款率', '判定']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in PRODUCT_ROWS:
    ws.append([r['platform'], r['window_label'], r['sku'], r['name'], r['big'], r['exposure'], r['clicks'],
               pct1(r['ctr']), r['orders'], pct1(r['conv']), r['gmv'], pct1(r['refund_rate_calc']), r['judge']])
autowidth(ws, [8, 13, 10, 22, 7, 9, 8, 8, 8, 9, 11, 9, 26])
wrap_all(ws, 4)

ws = wb.create_sheet('商品异常清单')
write_title(ws, '报告 · 商品级异常/结构性/观测清单（DCP-06/07/08）', 12)
ws.append([])
hdr = ['类型', '平台', '窗口', 'SKU', '商品名', '关键数值', '判定依据', '处置建议']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for typ, rows, advice in [
    ('引流异常', ANOM_TRAFFIC, '核查主图利益点/商品卡标题/排品顺序，下一窗口恢复前做A/B素材替换'),
    ('转化异常', ANOM_CONV, '核查券链路/满减门槛/价格锚点与口播脚本，10分钟内完成券后价复验'),
    ('质量异常', ANOM_QUALITY, '商品中心+客服联合核查价保、赠品与退换原因，必要时降库存推送权重'),
    ('大件结构性偏低', STRUCT_BIG, '不按异常偏低处置；保留大件讲解但改配场景演示与分期权益'),
    ('边界观测', OBS_TRAFFIC + OBS_CONV, '列入下一窗口复核，不计入异常清单'),
]:
    for r in rows:
        key = 'CTR %.1f%%；转化率 %.1f%%；退款率 %.1f%%；GMV %.2f元' % (r['ctr'] * 100, r['conv'] * 100, r['refund_rate_calc'] * 100, r['gmv'])
        ws.append([typ, r['platform'], r['window_label'], r['sku'], r['name'], key, r['judge'], advice])
autowidth(ws, [14, 8, 13, 10, 22, 46, 28, 70])
wrap_all(ws, 4)

ws = wb.create_sheet('汇总与处置建议')
write_title(ws, '报告 · 汇总与处置建议（DCP-09/10）', 4)
ws.append([])
hdr = ['对象', '处置建议', '时限', '责任方']
ws.append(hdr)
style_header(ws, ws.max_row, 4)
for r in [
    ['天猫爆发期红色预警', '复盘20:41-20:49跨店满减门槛错误；结算页、商品卡、口播三口径做开播前自动校验', '11-12 10:00前', '直播运营负责人+平台运营'],
    ['抖音爆发期黄色预警', '复盘21:34-21:44叠加券链路失效；券后价监控接入分钟级告警，下一高峰前完成回归', '11-12 12:00前', '直播中控+商品中心'],
    ['快手流量扰动排除项', '21:05-21:07扶持包切换不判商品转化断崖；流量侧单独复盘切换平滑度', '11-12 18:00前', '流量运营'],
    ['引流异常3条', '纸尿裤主图利益点与商品卡标题重做；抖音DB-L02两窗口连续低CTR须替换素材', '下一排期前', '内容运营'],
    ['转化异常3条', 'CP-FD01与FS-C01核查券链路、价格锚点与讲解脚本；低转化窗口不得继续置顶', '立即', '直播中控'],
    ['质量异常3条', '小家电价保/赠品口径统一，客服话术与商品详情页同步；退款率高SKU降推送权重', '24小时内', '商品中心+客服主管'],
    ['大件结构性偏低%d条' % len(STRUCT_BIG), '不按异常偏低处置；保留婴儿车/安全座椅/床垫场景演示，改用分期权益与线下门店体验预约承接', '本周内', '品类运营'],
    ['口径留痕', '全部GPM/CTR/转化率/退款率保留分母；分钟断崖须同时报告流量波动，避免把流量扰动误判为商品转化问题', '持续', '场控组长'],
]:
    ws.append(r)
autowidth(ws, [30, 90, 16, 24])
wrap_all(ws, 4)
wb.save(os.path.join(DEL, '双11巅峰夜直播商品转化监控报告（2025-11-11）.xlsx'))
print('deliverable done')

# ============================================================
# stats.json 数字自洽证据
# ============================================================
stats = dict(
    window=dict(date=MONITOR_DATE, span='20:00-23:59', minutes=MINUTES,
                platforms=PORDER, minute_rows=len(MINUTE_ROWS), product_rows=len(PRODUCT_ROWS),
                product_windows=WINDOW_N),
    phase=[dict(plat=x['plat'], platform=x['platform'], session=x['session'], tier=x['tier'],
                phase=x['phase'], entries=x['entries'], gmv=x['gmv'], orders=x['orders'],
                exposure=x['exposure'], clicks=x['clicks'], refund=x['refund'],
                gpm=round(x['gpm'], 4), target=x['target'], ach=round(x['ach'], 6),
                level=x['level'], ctr=round(x['ctr'], 6), conv=round(x['conv'], 6),
                refund_rate=round(x['refund_rate'], 6)) for x in PHASE_STATS],
    session=[dict(plat=x['plat'], platform=x['platform'], session=x['session'], tier=x['tier'],
                  entries=x['entries'], gmv=x['gmv'], orders=x['orders'], exposure=x['exposure'],
                  clicks=x['clicks'], refund=x['refund'], gpm=round(x['gpm'], 4),
                  weighted_target=round(x['target'], 4), ach=round(x['ach'], 6), level=x['level'],
                  ctr=round(x['ctr'], 6), conv=round(x['conv'], 6),
                  refund_rate=round(x['refund_rate'], 6)) for x in SESSION_STATS],
    cliff_events=[dict(plat=e['plat'], platform=e['platform'], start=e['start'], end=e['end'],
                       minutes=e['minutes'], max_drop=round(e['max_drop'], 6),
                       avg_drop=round(e['avg_drop'], 6), entry_min=round(e['entry_min'], 6),
                       entry_max=round(e['entry_max'], 6), minute_gpm_min=round(e['minute_gpm_min'], 4),
                       base_gpm_first=round(e['base_gpm_first'], 4), actual_gmv=e['actual_gmv'],
                       expected_gmv=round(e['expected_gmv'], 2), loss_gmv=round(e['loss_gmv'], 2),
                       cause=e['cause']) for e in CLIFF_EVENTS],
    traffic_exclusions=[dict(plat=e['plat'], platform=e['platform'], start=e['start'], end=e['end'],
                             minutes=e['minutes'], max_drop=round(e['max_drop'], 6),
                             entry_min=round(e['entry_min'], 6), entry_max=round(e['entry_max'], 6),
                             cause=e['cause']) for e in TRAFFIC_EXCLUSIONS],
    product=dict(
        traffic_anomaly=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                              exposure=r['exposure'], clicks=r['clicks'], ctr=round(r['ctr'], 6),
                              orders=r['orders'], conv=round(r['conv'], 6), gmv=r['gmv']) for r in ANOM_TRAFFIC],
        conversion_anomaly=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                                 exposure=r['exposure'], clicks=r['clicks'], ctr=round(r['ctr'], 6),
                                 orders=r['orders'], conv=round(r['conv'], 6), gmv=r['gmv']) for r in ANOM_CONV],
        quality_anomaly=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                              exposure=r['exposure'], clicks=r['clicks'], orders=r['orders'],
                              conv=round(r['conv'], 6), gmv=r['gmv'], refund=r['refund'],
                              refund_rate=round(r['refund_rate_calc'], 6)) for r in ANOM_QUALITY],
        structural_big=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                             clicks=r['clicks'], orders=r['orders'], conv=round(r['conv'], 6),
                             gmv=r['gmv']) for r in STRUCT_BIG],
        traffic_observation=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                                  exposure=r['exposure'], clicks=r['clicks'], ctr=round(r['ctr'], 6)) for r in OBS_TRAFFIC],
        conversion_observation=[dict(plat=r['plat'], platform=r['platform'], window=r['window_label'], sku=r['sku'],
                                     exposure=r['exposure'], clicks=r['clicks'], conv=round(r['conv'], 6),
                                     orders=r['orders']) for r in OBS_CONV],
        counts=dict(traffic=len(ANOM_TRAFFIC), conversion=len(ANOM_CONV), quality=len(ANOM_QUALITY),
                    structural_big=len(STRUCT_BIG), traffic_obs=len(OBS_TRAFFIC),
                    conversion_obs=len(OBS_CONV), quality_obs=len(OBS_QUALITY)),
    ),
    total=dict(gmv=round(TOTAL_GMV, 2), entries=TOTAL_ENTRIES, orders=TOTAL_ORDERS,
               refund=round(TOTAL_REFUND, 2), exposure=TOTAL_EXPOSURE, clicks=TOTAL_CLICKS,
               gpm=round(TOTAL_GMV / TOTAL_ENTRIES * 1000, 4),
               ctr=round(TOTAL_CLICKS / TOTAL_EXPOSURE, 6),
               conv=round(TOTAL_ORDERS / TOTAL_CLICKS, 6),
               refund_rate=round(TOTAL_REFUND / TOTAL_GMV, 6)),
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
