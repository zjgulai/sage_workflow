#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274463012 本地供给运营工作流 > 监控商家在线状态（P1，meta_hit=true）
场景：棉朵BloomBaby 同城即时零售（杭州）「24小时营业」标签月度合规巡检。
  与同 s3 姊妹题差异：
  - T2（7709037448731578155）= 双11大促日在线监控：离线告警+断网恢复+接单率台账；
  - T3（7709037456607727423）= 夜间值守在线监控：22:00-06:00覆盖率+自动开关店核验；
  - 本题 T5 = 平台巡检合规监控：商家宣称24h营业（承诺口径）vs 台账实际下线时长核验，
    报备抵扣有效性、平台故障豁免、连续失联直触条款、观察组豁免、保证金扣罚阶梯。
输入：附件01 巡检台账(679行商家×标签生效日)、附件02 合规扣罚规则CSP-01~10、
  附件03 报备下线与平台故障登记、附件04 24h标签商家档案(24家)、
  附件05 夜间时段需求分布。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json（数字自洽证据）
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037519274463012")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

# ============ 口径常量（CSP-01~10） ============
DAYS = [date(2025, 11, d) for d in range(1, 31)]          # 巡检窗口 2025-11-01~11-30
WIN_END = DAYS[-1]
FULL_MIN = 1440        # 24h承诺应在线
EXEMPT_MIN = 30        # 每日03:00-03:30系统维护豁免
BASE_MIN = FULL_MIN - EXEMPT_MIN                          # 考核基准 1410min/日
FAULT_DATE = date(2025, 11, 12)                           # 平台故障日
FAULT_SPAN = 180       # 02:00-05:00 派单网关故障
LOST_GAP = BASE_MIN * 0.30          # 单日履约率<70% → 失联日：考核缺口>423
G_A, G_B, G_C = 0.95, 0.90, 0.80    # 月度评级阈值
RPT_CAP, RPT_MAXN = 240, 3          # 报备单次抵扣上限/月有效次数
OBS_DAYS = 14                       # 标签生效日数<14 → 观察组

def grade(rate):
    return 'A' if rate >= G_A else 'B' if rate >= G_B else 'C' if rate >= G_C else 'D'

# ============ 商家档案（附件04） ============
# mid: (名称, 网格, 层级, 保证金基数, 标签授予日, 历史违规次数)
MERCHANTS = {
 'HZ-01': ('棉朵自营·滨江宝龙店', 'G-01', '头部', 30000, date(2025, 3, 2), 0),
 'HZ-02': ('亲亲宝贝孕婴·西湖店', 'G-02', '成长', 20000, date(2025, 4, 11), 0),
 'HZ-03': ('麦芽小镇母婴·拱墅店', 'G-03', '成长', 20000, date(2025, 5, 6), 0),
 'HZ-04': ('贝安到家·上城集合店', 'G-04', '头部', 30000, date(2025, 3, 20), 0),
 'HZ-05': ('小树熊母婴·余杭店', 'G-05', '社区', 12000, date(2025, 6, 15), 1),
 'HZ-06': ('暖宝星球·钱江新城店', 'G-06', '成长', 20000, date(2025, 4, 28), 0),
 'HZ-07': ('初乳小铺·城西银泰店', 'G-07', '社区', 12000, date(2025, 7, 3), 0),
 'HZ-08': ('咕咚母婴·下沙店', 'G-08', '成长', 20000, date(2025, 5, 19), 0),
 'HZ-09': ('星愿宝贝·奥体店', 'G-01', '成长', 20000, date(2025, 6, 8), 0),
 'HZ-10': ('叮当奶瓶·武林店', 'G-02', '社区', 12000, date(2025, 7, 22), 1),
 'HZ-11': ('沐沐母婴·九堡店', 'G-03', '社区', 12000, date(2025, 8, 9), 0),
 'HZ-12': ('安睡小窝·滨江店', 'G-04', '成长', 20000, date(2025, 6, 30), 0),
 'HZ-13': ('糯米亲子·未来科技城店', 'G-05', '成长', 20000, date(2025, 8, 15), 0),
 'HZ-14': ('憨豆母婴·申花店', 'G-06', '成长', 20000, date(2025, 7, 14), 0),
 'HZ-15': ('小象吨吨·转塘店', 'G-07', '成长', 20000, date(2025, 9, 2), 0),
 'HZ-16': ('柚柚母婴·良渚店', 'G-08', '社区', 12000, date(2025, 9, 20), 1),
 'HZ-17': ('糖堆儿·临平店', 'G-01', '社区', 12000, date(2025, 8, 26), 1),
 'HZ-18': ('兜兜百货母婴仓·乔司店', 'G-02', '成长', 20000, date(2025, 5, 25), 2),
 'HZ-19': ('盼盼母婴·丁桥店', 'G-03', '社区', 12000, date(2025, 6, 19), 1),
 'HZ-20': ('夜灯宝贝·大关店', 'G-04', '成长', 20000, date(2025, 4, 2), 2),
 'HZ-21': ('速达母婴仓·笕桥店', 'G-05', '成长', 20000, date(2025, 3, 30), 2),
 'HZ-22': ('星橙母婴·滨江浦沿店', 'G-06', '头部', 30000, date(2025, 7, 11), 1),
 'HZ-23': ('初眠母婴·闲林店', 'G-07', '社区', 12000, date(2025, 11, 18), 0),
 'HZ-24': ('云芽母婴·崇贤店', 'G-08', '社区', 12000, date(2025, 11, 25), 0),
}
MORDER = sorted(MERCHANTS)
rng = random.Random(20251130)

# ============ 台账生成：merchant -> {date: (实际离线min, 夜间离线min, 备注)} ============
LEDGER = {m: {} for m in MORDER}

def fill(mid, lo, hi, nr=(0.4, 0.6), note=''):
    """每日实际离线=lo..hi 随机；夜间离线占比 nr 区间。"""
    for d in DAYS:
        if d < MERCHANTS[mid][4]:
            continue
        off = rng.randint(lo, hi)
        night = min(off, round(off * rng.uniform(*nr)))
        LEDGER[mid][d] = [off, night, note]

def put(mid, ymd, off, night, note):
    LEDGER[mid][date(2025, 11, ymd)] = [off, night, note]

# A组 稳定合规 HZ-01~12：日离线0~18min
for m in MORDER[:12]:
    fill(m, 0, 18, nr=(0.4, 0.6))
# 报备商家的报备日离线需≥报备抵扣
put('HZ-03', 8, 70, 20, '设备检修报备下线60min（R-07）')
put('HZ-09', 22, 95, 25, '门店盘点报备下线90min（R-08）')
# HZ-13 故障豁免压线A：日离线66~76（夜间偏重85%），11-12故障日离线210/夜间200
fill('HZ-13', 66, 76, nr=(0.8, 0.9), note='夜间值守人手紧，零星掉线')
put('HZ-13', 12, 210, 200, '凌晨机房断电+平台故障叠加')
# HZ-14 B档：日离线88~102
fill('HZ-14', 88, 102, nr=(0.5, 0.65))
# HZ-15 月B+连续2失联→黄牌：11-05/11-06 系统升级事故
fill('HZ-15', 78, 92, nr=(0.5, 0.6))
put('HZ-15', 5, 700, 300, 'ERP升级事故，白天长时间下线')
put('HZ-15', 6, 680, 280, 'ERP升级事故持续，未报备')
# HZ-16 B档+报备360(cap240)：11-19 冷库改造
fill('HZ-16', 108, 122, nr=(0.45, 0.6))
put('HZ-16', 19, 360, 60, '冷库改造报备下线360min（R-05，单次抵扣上限240）')
# HZ-17 报备受益者：日常132~148 + 报备日加大
fill('HZ-17', 132, 148, nr=(0.5, 0.6))
put('HZ-17', 5, 260, 60, '货架改造报备240min（R-01）')
put('HZ-17', 13, 250, 55, '消防整改报备240min（R-02）')
put('HZ-17', 21, 200, 45, '收银系统更换报备180min（R-03）')
put('HZ-17', 27, 300, 70, '搬仓报备300min（R-04，月第4次超3次上限）')
# HZ-18 C档：日离线178~192，报备未提前24h无效
fill('HZ-18', 178, 192, nr=(0.55, 0.7))
put('HZ-18', 17, 280, 90, '未提前24h报备，下线全额计缺口（R-06无效）')
# HZ-19 C档：每周日店休未报备（失联日），平日28~42
SUNDAYS = [date(2025, 11, d) for d in (2, 9, 16, 23, 30)]
fill('HZ-19', 28, 42, nr=(0.4, 0.55))
for d in SUNDAYS:
    LEDGER['HZ-19'][d] = [790, 150, '周日店休未报备（06:00-19:00）']
# HZ-20 C档：夜间惯性下线（00:30-05:30），日离线198~212全部夜间
fill('HZ-20', 198, 212, nr=(1.0, 1.0), note='夜间值守不足，惯性下线')
# HZ-21 D档：慢性下线490~510（夜间340~360）
fill('HZ-21', 490, 510, nr=(0.68, 0.72), note='经营异常，长时间失联')
# HZ-22 红牌直触：11-10~12 三连失联（11-12含故障豁免仍失联）
fill('HZ-22', 68, 82, nr=(0.5, 0.6))
put('HZ-22', 10, 600, 400, '店长离职交接，门店长时间下线')
put('HZ-22', 11, 650, 380, '交接混乱持续下线')
put('HZ-22', 12, 700, 400, '交接混乱+平台故障叠加')
# HZ-23 观察组（11-18授牌，13个生效日）：~71% + 4个非连续失联日
fill('HZ-23', 380, 420, nr=(0.6, 0.7), note='新授牌，夜间值守未配齐')
for ymd, off, nt in [(19, 540, 200), (22, 545, 210), (26, 550, 220), (29, 535, 190)]:
    put('HZ-23', ymd, off, nt, '新授牌试运行，长时间下线')
# HZ-24 观察组（11-25授牌，6个生效日）：日离线35~45
fill('HZ-24', 35, 45, nr=(0.5, 0.6), note='新授牌试运行')

# ============ 报备登记（附件03 sheet1）与有效性引擎（CSP-06） ============
# (编号, 商家, 提交时间, 计划开始, 计划下线min, 事由)
REPORTS = [
    ('R-01', 'HZ-17', '2025-11-03 10:00', '2025-11-05 10:00', 240, '货架改造'),
    ('R-02', 'HZ-17', '2025-11-11 09:00', '2025-11-13 09:00', 240, '消防整改'),
    ('R-03', 'HZ-17', '2025-11-19 14:00', '2025-11-21 14:00', 180, '收银系统更换'),
    ('R-04', 'HZ-17', '2025-11-24 09:00', '2025-11-27 08:00', 300, '搬仓'),
    ('R-05', 'HZ-16', '2025-11-16 10:00', '2025-11-19 06:00', 360, '冷库改造'),
    ('R-06', 'HZ-18', '2025-11-16 20:00', '2025-11-17 06:00', 240, '电路检修'),
    ('R-07', 'HZ-03', '2025-11-05 14:00', '2025-11-08 14:00', 60, '设备检修'),
    ('R-08', 'HZ-09', '2025-11-20 10:00', '2025-11-22 15:00', 90, '门店盘点'),
]

def judge_reports():
    """有效性：提交≥24h提前；每商家每自然月按开始时间取前3条有效；单次抵扣≤240min。"""
    res = []
    for rid, m, sub, start, mins, why in sorted(REPORTS, key=lambda r: r[3]):
        d0 = date.fromisoformat(start[:10])
        ahead_h = (__import__('datetime').datetime.fromisoformat(start)
                   - __import__('datetime').datetime.fromisoformat(sub)).total_seconds() / 3600
        res.append(dict(rid=rid, mid=m, submit=sub, start=start, mins=mins, why=why,
                        date=d0, ahead_h=round(ahead_h, 1), valid=None, deduct=0, reason=''))
    for m in MORDER:
        cnt = 0
        for r in [x for x in res if x['mid'] == m]:
            if r['ahead_h'] < 24:
                r['valid'], r['reason'] = False, f'提交距开始仅{r["ahead_h"]:.0f}h<24h，未提前报备'
                continue
            cnt += 1
            if cnt > RPT_MAXN:
                r['valid'], r['reason'] = False, f'月有效报备第{cnt}次>上限{RPT_MAXN}次'
                continue
            off = LEDGER[m].get(r['date'], [0])[0]
            r['valid'] = True
            r['deduct'] = min(r['mins'], RPT_CAP, off)
            r['reason'] = (f'有效报备第{cnt}次；单次上限{RPT_CAP}min'
                           + (f'，报备{r["mins"]}min仅抵扣{r["deduct"]}min' if r['deduct'] < r['mins'] else ''))
    return res

REPORT_RES = judge_reports()
DEDUCT = {}  # (mid, date) -> 报备抵扣min
for r in REPORT_RES:
    if r['valid']:
        DEDUCT[(r['mid'], r['date'])] = DEDUCT.get((r['mid'], r['date']), 0) + r['deduct']

# ============ 台账聚合（考核引擎） ============
ROWS = []   # 明细行
for m in MORDER:
    for d in sorted(LEDGER[m]):
        off, night, note = LEDGER[m][d]
        ded = DEDUCT.get((m, d), 0)
        exm = min(night, FAULT_SPAN) if d == FAULT_DATE else 0
        gap = max(0, off - ded - exm)
        ngap = max(0, night - exm)
        rate = (BASE_MIN - gap) / BASE_MIN
        ROWS.append(dict(mid=m, date=d, off=off, night=night, ded=ded, exm=exm,
                         gap=gap, ngap=ngap, rate=rate, day_g=grade(rate),
                         lost=rate < 0.70, note=note))

SUMMARY = {}
for m in MORDER:
    rs = [r for r in ROWS if r['mid'] == m]
    n = len(rs)
    s_off = sum(r['off'] for r in rs); s_gap = sum(r['gap'] for r in rs)
    s_ded = sum(r['ded'] for r in rs); s_exm = sum(r['exm'] for r in rs)
    s_ngap = sum(r['ngap'] for r in rs)
    mrate = (n * BASE_MIN - s_gap) / (n * BASE_MIN)
    # 失联日与最长连续失联
    lost = [r['date'] for r in rs if r['lost']]
    run = mx = 0; prev = None
    for r in rs:
        if r['lost']:
            run = run + 1 if prev == r['date'] - timedelta(days=1) else 1
            mx = max(mx, run)
        else:
            run = 0
        prev = r['date']
    obs = n < OBS_DAYS
    mg = grade(mrate)
    # 处置：直触优先（CSP-05），观察组只警示（CSP-09）
    if obs:
        disp, card, fee = '书面警示（观察组）', '—', 0
    elif mx >= 3 or mg == 'D':
        disp, card, fee = '红牌：摘除24h标签+30日禁复申', '红牌', round(MERCHANTS[m][3] * 0.05)
    elif mx >= 2 or mg == 'C':
        disp, card, fee = '黄牌：流量降权7天', '黄牌', round(MERCHANTS[m][3] * 0.02)
    elif mg == 'B':
        disp, card, fee = '限期整改（3日复评）', '—', 0
    else:
        disp, card, fee = '合规（无处置）', '—', 0
    SUMMARY[m] = dict(days=n, off=s_off, ded=s_ded, exm=s_exm, gap=s_gap, ngap=s_ngap,
                      mrate=round(mrate, 4), mg=mg, lost_n=len(lost), lost_mx=mx,
                      obs=obs, disp=disp, card=card, fee=fee)

# ============ 打印关键数字（校核） ============
gc = {g: sum(1 for s in SUMMARY.values() if s['mg'] == g) for g in 'ABCD'}
dc = {}
for s in SUMMARY.values():
    dc[s['disp']] = dc.get(s['disp'], 0) + 1
print('行数:', len(ROWS), '商家日分母:', sum(s['days'] for s in SUMMARY.values()) * BASE_MIN)
print('月级分布:', gc, '处置分布:', dc)
print('失联商家日:', sum(s['lost_n'] for s in SUMMARY.values()),
      '扣罚合计:', sum(s['fee'] for s in SUMMARY.values()))
for m in MORDER:
    s = SUMMARY[m]
    print(f"{m} n={s['days']:2d} off={s['off']:5d} ded={s['ded']:4d} exm={s['exm']:3d} "
          f"gap={s['gap']:5d} rate={s['mrate']*100:5.1f}% {s['mg']} 失联{s['lost_n']:2d}/连{s['lost_mx']:2d} "
          f"夜{s['ngap']:5d} {s['disp']} 罚{s['fee']}")

# ============ 写 xlsx ============
def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for nt in notes:
            ws.cell(r, 1, nt).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# ---- 附件01 巡检台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家×日巡检明细'
data = [[r['mid'], MERCHANTS[r['mid']][0], MERCHANTS[r['mid']][1], r['date'].isoformat(),
         FULL_MIN, BASE_MIN, r['off'], r['night'], r['note'] or '—'] for r in ROWS]
sheet(ws, ['商家编号', '商家名称', '网格', '日期', '应在线承诺(min)', '考核基准(min)',
           '实际离线(min)', '其中夜间00-06离线(min)', '异常备注'],
      data, [10, 22, 8, 12, 15, 13, 13, 19, 44],
      f'棉朵BloomBaby 同城即时零售（杭州） · 24小时营业标签巡检台账（2025-11-01~11-30，{len(ROWS)}条=24商家×标签生效日）',
      notes=['口径说明：①应在线承诺=1440min/日；考核基准=1410min/日（每日03:00-03:30系统维护豁免30min，CSP-01）。',
             '②实际离线=考核时段内商家不可接单分钟数（维护窗内下线不计）；夜间离线=其中00:00-06:00部分。',
             '③本表为原始台账：报备抵扣与平台故障豁免未扣除，须结合附件03按CSP-06/CSP-10计算考核缺口。',
             '④台账仅含标签生效日记录（HZ-23生效2025-11-18共13条、HZ-24生效2025-11-25共6条）。'],
      )
ws2 = wb.create_sheet('日汇总')
rows2 = []
for d in DAYS:
    rs = [r for r in ROWS if r['date'] == d]
    if not rs: continue
    rows2.append([d.isoformat(), len(rs), sum(r['off'] for r in rs),
                  sum(r['night'] for r in rs), sum(r['gap'] for r in rs),
                  f"{(len(rs)*BASE_MIN - sum(r['gap'] for r in rs))/(len(rs)*BASE_MIN)*100:.1f}%"])
sheet(ws2, ['日期', '在营商家数', '实际离线合计(min)', '夜间离线合计(min)', '考核缺口合计(min)', '当日承诺履约率'],
      rows2, [12, 12, 17, 19, 17, 15],
      '分日巡检汇总（考核缺口=实际离线−报备抵扣−故障豁免，按CSP口径）',
      notes=['当日承诺履约率=1−考核缺口合计÷(在营商家数×1410)。'], )
wb.save(os.path.join(ATT, '附件01_24h标签商家在线巡检台账.xlsx'))

# ---- 附件02 合规扣罚规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规扣罚规则'
rules = [
    ['CSP-01', '考核基准', '24h标签商家应在线=1440min/日；每日03:00-03:30系统统一维护豁免30min；考核基准=1410min/日在营日', '分母口径'],
    ['CSP-02', '承诺履约率', '考核缺口=实际离线−有效报备抵扣−平台故障豁免（≥0）；承诺履约率=(1410−考核缺口)÷1410，保留1位小数', '核心指标'],
    ['CSP-03', '单日失联判定', '单日承诺履约率<70%（考核缺口>423min）记为失联日', '过程信号'],
    ['CSP-04', '月度评级', '月承诺履约率=1−Σ考核缺口÷(标签生效日数×1410)；A≥95%合规、B[90%,95%)限期整改、C[80%,90%)黄牌扣罚、D<80%红牌摘牌；分母=窗口内标签生效日数', '分级口径'],
    ['CSP-05', '连续失联直触', '连续≥2个失联日直触黄牌，连续≥3个失联日直触红牌摘牌；直触优先于月度评级（月级B/C仍按直触升级处置）', '从严条款'],
    ['CSP-06', '报备抵扣', '计划下线须提前≥24h报备方有效：单次抵扣≤240min、每商家每自然月有效≤3次（按开始时间顺序取前3）；未报备/报备无效的下线全额计考核缺口', '合规减项'],
    ['CSP-07', '扣罚阶梯', '黄牌=流量降权7天+扣保证金基数2%；红牌=摘除24h标签+扣保证金基数5%+30日内不得重新申请；保证金基数见附件04', '扣罚口径'],
    ['CSP-08', '整改处置', '月级B（限期整改）=书面整改函+3个工作日复评；月级A=合规无处置', '处置口径'],
    ['CSP-09', '观察组', '标签生效日数<14天的商家列观察组：月度评级照常计算标注，但只做书面警示，不扣罚、不降权、不摘牌', '新手保护'],
    ['CSP-10', '平台故障豁免', '平台侧故障时段内的商家离线不计考核缺口（按分钟计、≤故障时长，以故障时段内夜间/对应时段离线为准）；故障清单见附件03', '平台责任豁免'],
]
sheet(ws, ['规则编号', '规则名称', '判定条件', '设计目的'], rules, [10, 18, 96, 14],
      '棉朵BloomBaby 同城即时零售 · 24小时营业标签合规巡检扣罚规则（CSP-01~10，2025年11月版）',
      notes=['巡检口径：承诺履约率只衡量「宣称24h在线」的兑现程度，不等于履约完成率；扣罚与摘牌按CSP-07阶梯执行。'])
wb.save(os.path.join(ATT, '附件02_24h承诺在线合规扣罚规则CSP-01~10.xlsx'))

# ---- 附件03 报备与故障登记 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报备下线登记'
data = [[r['rid'], r['mid'], MERCHANTS[r['mid']][0], r['submit'], r['start'],
         f"{r['mins']}min（约{r['mins']//60}h{r['mins']%60}m）", r['why']] for r in REPORT_RES]
sheet(ws, ['报备编号', '商家编号', '商家名称', '报备提交时间', '计划下线开始', '计划下线时长', '事由'],
      data, [10, 10, 22, 17, 17, 17, 22],
      f'棉朵BloomBaby · 计划下线报备登记（2025-11，{len(REPORT_RES)}条）',
      notes=['有效性按CSP-06判定：提交须早于计划开始≥24h；每商家每自然月有效≤3次（按开始时间取前3）；单次抵扣≤240min。',
             '报备抵扣还须≤当日实际离线；报备记录是否抵扣及抵扣多少由考核引擎计算，本表不预置结论。'])
ws2 = wb.create_sheet('平台故障事件')
sheet(ws2, ['事件编号', '故障时段', '故障时长(min)', '影响范围', '豁免口径', '值班记录'],
      [['F-01', '2025-11-12 02:00~05:00', FAULT_SPAN, '全量24h标签商家',
        '故障时段内（02:00-05:00）商家离线不计考核缺口，豁免≤180min（CSP-10）',
        '派单网关故障，03:40切换备用链路恢复，平台侧责任']],
      [10, 22, 14, 20, 56, 40],
      '棉朵BloomBaby · 平台侧故障事件登记（CSP-10豁免依据）',
      notes=['豁免仅覆盖故障时段内离线：商家当日夜间离线<180min按实际豁免，>180min超出部分仍计缺口。'])
wb.save(os.path.join(ATT, '附件03_报备下线与平台故障登记.xlsx'))

# ---- 附件04 商家档案 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '标签商家档案'
data = [[m, MERCHANTS[m][0], MERCHANTS[m][1], MERCHANTS[m][2], MERCHANTS[m][3],
         MERCHANTS[m][4].isoformat(),
         (WIN_END - max(MERCHANTS[m][4], DAYS[0])).days + 1,
         '观察组' if (WIN_END - max(MERCHANTS[m][4], DAYS[0])).days + 1 < OBS_DAYS else '常规',
         MERCHANTS[m][5]] for m in MORDER]
sheet(ws, ['商家编号', '商家名称', '网格', '层级', '保证金基数(元)', '标签授予日',
           '窗口内生效日数', '巡检分组', '历史违规次数'],
      data, [10, 24, 8, 8, 14, 12, 15, 10, 13],
      '棉朵BloomBaby · 24小时营业标签商家档案（24家，杭州，2025-11巡检口径）',
      notes=['窗口内生效日数=巡检窗口(11-01~11-30)内标签处于生效状态的天数，为月度评级分母（CSP-04）。',
             '生效日数<14天→观察组（CSP-09）：HZ-23(13天)、HZ-24(6天)。',
             '保证金基数为扣罚阶梯（CSP-07）计罚基数：黄牌扣2%、红牌扣5%。'])
wb.save(os.path.join(ATT, '附件04_24h标签商家档案.xlsx'))

# ---- 附件05 夜间时段需求分布 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '时段需求分布'
HOURLY = [88, 61, 44, 36, 33, 51, 96, 168, 235, 301, 342, 356,
          331, 289, 262, 274, 305, 361, 428, 456, 402, 318, 221, 142]
tot = sum(HOURLY)
data = [[f'{h:02d}:00-{(h+1)%24:02d}:00', HOURLY[h], f'{HOURLY[h]/tot*100:.2f}%',
         '夜间时段' if 0 <= h < 6 else '日间时段'] for h in range(24)]
data.append(['00:00-06:00合计', sum(HOURLY[:6]), f'{sum(HOURLY[:6])/tot*100:.2f}%', '夜间时段'])
data.append(['全日合计', tot, '100.00%', '—'])
sheet(ws, ['时段', '频道日均订单(单)', '占比', '时段分组'], data, [18, 16, 10, 12],
      '棉朵BloomBaby 同城即时零售（杭州） · 分时段订单需求分布（2025-11日均）',
      notes=['00:00-06:00夜间订单313单/日、占比5.2%，为24h标签核心价值时段（母婴应急：发烧/断奶粉/尿不湿）。',
             '夜间缺口×需求交叉用于评估下线伤害度，不改变考核评级。'])
ws2 = wb.create_sheet('网格夜间需求')
GD = {'G-01': 52, 'G-02': 47, 'G-03': 41, 'G-04': 38, 'G-05': 36, 'G-06': 44, 'G-07': 30, 'G-08': 25}
sheet(ws2, ['网格', '夜间00-06日均订单(单)', '占全城夜间比重'],
      [[g, v, f'{v/sum(GD.values())*100:.1f}%'] for g, v in GD.items()],
      [10, 20, 16],
      '分网格夜间需求（00:00-06:00合计313单/日）', notes=['用于定位夜间缺口商家的需求损失。'])
wb.save(os.path.join(ATT, '附件05_夜间时段需求分布.xlsx'))

# ---- 交付物：24小时营业标签合规巡检与扣罚报告 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '巡检总览'
n_lost = sum(s['lost_n'] for s in SUMMARY.values())
den = sum(s['days'] for s in SUMMARY.values()) * BASE_MIN
sgap = sum(s['gap'] for s in SUMMARY.values())
fee_y = [m for m in MORDER if SUMMARY[m]['card'] == '黄牌']
fee_r = [m for m in MORDER if SUMMARY[m]['card'] == '红牌']
ov = [
    ['巡检窗口', '2025-11-01 ~ 2025-11-30（30天）'],
    ['巡检对象', '杭州「24小时营业」标签商家24家（头部4/成长12/社区8），台账679商家日'],
    ['考核口径', '应在线1440min−维护豁免30min=考核基准1410min/日；月承诺履约率=1−Σ考核缺口÷(生效日数×1410)'],
    ['全城承诺履约率', f'1−{sgap}÷{den}={(1-sgap/den)*100:.1f}%'],
    ['月度评级分布', f'A合规{gc["A"]}家、B限期整改{gc["B"]}家、C黄牌档{gc["C"]}家、D红牌档{gc["D"]}家'],
    ['处置分布', f'合规{dc.get("合规（无处置）",0)}家、限期整改{dc.get("限期整改（3日复评）",0)}家、黄牌{len(fee_y)}家、红牌摘牌{len(fee_r)}家、观察警示{dc.get("书面警示（观察组）",0)}家'],
    ['失联商家日', f'{n_lost}个（单日履约率<70%）'],
    ['扣罚合计', f'{sum(s["fee"] for s in SUMMARY.values())}元＝黄牌{"+".join(str(SUMMARY[m]["fee"]) for m in fee_y)}＋红牌{"+".join(str(SUMMARY[m]["fee"]) for m in fee_r)}'],
    ['报备抵扣', f'有效报备{sum(1 for r in REPORT_RES if r["valid"])}条、无效{sum(1 for r in REPORT_RES if not r["valid"])}条；抵扣合计{sum(r["deduct"] for r in REPORT_RES)}min'],
    ['平台故障豁免', f'F-01(11-12 02:00-05:00)豁免合计{sum(s["exm"] for s in SUMMARY.values())}min'],
    ['直触条款', 'HZ-22连续3失联日→红牌直触（月级91.0%仍摘牌）；HZ-15连续2失联日→黄牌直触（月级91.1%仍扣罚）'],
    ['观察组', 'HZ-23(生效13天，评级D档68.6%)与HZ-24(6天，97.2%)只书面警示不扣罚'],
]
sheet(ws, ['巡检项', '结论'], ov, [18, 110],
      '棉朵BloomBaby · 24小时营业标签合规巡检与扣罚报告（2025-11）· 巡检总览')

ws = wb.create_sheet('商家月度评级与处置')
data = [[m, MERCHANTS[m][0], SUMMARY[m]['days'], SUMMARY[m]['off'], SUMMARY[m]['ded'],
         SUMMARY[m]['exm'], SUMMARY[m]['gap'], f"{SUMMARY[m]['mrate']*100:.1f}%",
         SUMMARY[m]['mg'], SUMMARY[m]['lost_n'], SUMMARY[m]['lost_mx'], SUMMARY[m]['ngap'],
         '观察组' if SUMMARY[m]['obs'] else '常规', SUMMARY[m]['disp'],
         SUMMARY[m]['fee'] if SUMMARY[m]['fee'] else '—'] for m in MORDER]
sheet(ws, ['商家编号', '商家名称', '生效日数', '实际离线(min)', '报备抵扣(min)', '故障豁免(min)',
           '考核缺口(min)', '月承诺履约率', '月级', '失联日数', '最长连续失联', '夜间缺口(min)',
           '分组', '处置', '扣罚金额(元)'],
      data, [10, 22, 10, 13, 13, 13, 13, 13, 7, 9, 13, 13, 9, 26, 13],
      '24家标签商家月度评级与处置（按商家编号排序）',
      notes=['月级按数值评级（CSP-04）；处置=直触条款(CSP-05)与月级取重、观察组(CSP-09)只警示。'])

ws = wb.create_sheet('失联日明细')
data = [[r['mid'], MERCHANTS[r['mid']][0], r['date'].isoformat(), r['off'], r['ded'],
         r['exm'], r['gap'], f"{r['rate']*100:.1f}%", r['note']] for r in ROWS if r['lost']]
sheet(ws, ['商家编号', '商家名称', '日期', '实际离线(min)', '报备抵扣(min)', '故障豁免(min)',
           '考核缺口(min)', '单日履约率', '备注'],
      data, [10, 22, 12, 13, 13, 13, 13, 12, 40],
      f'失联日明细（{len(data)}商家日，单日履约率<70%）',
      notes=['连续失联判定见评级表「最长连续失联」列：HZ-22连续3日直触红牌、HZ-15连续2日直触黄牌、HZ-19每周日孤立失联。'])

ws = wb.create_sheet('扣罚与处置清单')
acts = []
for m in MORDER:
    s = SUMMARY[m]
    if s['disp'].startswith('红牌'):
        why = '月级D(<80%)' if s['mg'] == 'D' else f'连续{s["lost_mx"]}失联日直触（月级{s["mg"]}）'
        acts.append([m, MERCHANTS[m][0], '红牌', '摘除24h标签+流量清零+30日禁复申+扣保证金5%',
                     MERCHANTS[m][3], s['fee'], why])
    elif s['disp'].startswith('黄牌'):
        why = '月级C[80%,90%)' if s['mg'] == 'C' else f'连续{s["lost_mx"]}失联日直触（月级{s["mg"]}）'
        acts.append([m, MERCHANTS[m][0], '黄牌', '流量降权7天+扣保证金2%+约谈店长',
                     MERCHANTS[m][3], s['fee'], why])
    elif s['disp'].startswith('限期'):
        acts.append([m, MERCHANTS[m][0], '—', '书面整改函+3个工作日复评', '—', 0,
                     f'月级B（{s["mrate"]*100:.1f}%）'])
    elif s['obs']:
        acts.append([m, MERCHANTS[m][0], '—', '书面警示（观察组不扣罚）', '—', 0,
                     f'观察组生效{s["days"]}天，月级数值{s["mg"]}'])
acts.sort(key=lambda r: ({'红牌': 0, '黄牌': 1, '—': 2}[r[2]], r[0]))
sheet(ws, ['商家编号', '商家名称', '罚则等级', '处置动作', '保证金基数(元)', '扣罚金额(元)', '触发依据'],
      acts, [10, 22, 10, 40, 14, 13, 34],
      f'扣罚与处置清单（黄牌{len(fee_y)}家/红牌{len(fee_r)}家/整改{dc.get("限期整改（3日复评）",0)}家/警示{dc.get("书面警示（观察组）",0)}家，扣罚合计{sum(s["fee"] for s in SUMMARY.values())}元）',
      notes=['扣罚金额=保证金基数×扣点（黄牌2%/红牌5%，CSP-07），四舍五入至元。'])

ws = wb.create_sheet('口径与申诉说明')
sheet(ws, ['项目', '说明'], [
    ['承诺口径', '24h标签=承诺全时段可接单；应在线1440min/日，维护窗03:00-03:30豁免30min，考核基准1410min'],
    ['考核缺口', '实际离线−有效报备抵扣−平台故障豁免（≥0）；报备有效性：提前≥24h/单次≤240min/月≤3次'],
    ['评级与分母', '月履约率=1−Σ考核缺口÷(生效日数×1410)；HZ-23分母=13×1410、HZ-24分母=6×1410，不按30天'],
    ['直触优先', '连续≥2失联日→黄牌、连续≥3→红牌，优先级高于月度评级数值'],
    ['观察组', '生效<14天只书面警示；HZ-23数值达D档仍不摘牌（复核期至12月中旬）'],
    ['夜间缺口', '夜间00-06缺口单列：HZ-20缺口全部落于夜间（夜间值守不足），与附件05夜间需求交叉用于伤害度评估'],
    ['申诉通道', '扣罚通知后5个工作日内可向平台治理组申诉，附台账/监控证据；平台故障豁免争议按F-01值班记录复核'],
], [16, 110], '口径与申诉说明')
wb.save(os.path.join(DEL, '24小时营业标签合规巡检与扣罚报告（2025-11）.xlsx'))

# ---- stats.json ----
stats = dict(
    window='2025-11-01~11-30', base_min=BASE_MIN, ledger_rows=len(ROWS),
    merchants=len(MORDER), merchant_days=sum(s['days'] for s in SUMMARY.values()),
    grade_counts=gc, dispositions=dc, lost_days=n_lost,
    total_gap=sgap, total_deduct=sum(s['ded'] for s in SUMMARY.values()),
    total_exempt=sum(s['exm'] for s in SUMMARY.values()),
    city_rate=round(1 - sgap / den, 4),
    fee_total=sum(s['fee'] for s in SUMMARY.values()),
    yellow=[{m: SUMMARY[m]['fee']} for m in fee_y],
    red=[{m: SUMMARY[m]['fee']} for m in fee_r],
    reports=dict(valid=sum(1 for r in REPORT_RES if r['valid']),
                 invalid=sum(1 for r in REPORT_RES if not r['valid']),
                 deduct_total=sum(r['deduct'] for r in REPORT_RES),
                 detail={r['rid']: dict(valid=r['valid'], deduct=r['deduct'], reason=r['reason'])
                         for r in REPORT_RES}),
    summary={m: {k: (v.isoformat() if isinstance(v, date) else v) for k, v in s.items()}
             for m, s in SUMMARY.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('saved stats.json')
