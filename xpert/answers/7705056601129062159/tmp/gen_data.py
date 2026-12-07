#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056601129062159 · 本地供给运营工作流/监控商家在线状态（B3）
场景：朵芽母婴跨境平台 Dooya「同城速配」计划，双11首周(2025-11-08~11-14)
40家本地合作商家在线状态监控周报。
产出：attachments 4份 + tmp/derived.json（周度评级结果，引擎口径）
数据源：tmp/wave57_common.py（确定性生成）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave57_common as W
from openpyxl import Workbook
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056601129062159'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ROWS = W.online_rows()          # 279行：商家×在营日
SERVICE_MIN = W.SERVICE_HOURS   # 720

# ============ 周度汇总（引擎口径） ============
per = defaultdict(list)
for r in ROWS:
    per[r['mid']].append(r)
summary = {}
for m, rs in per.items():
    n = len(rs)
    tot_min = sum(r['online_min'] for r in rs)
    avg = tot_min / (n * SERVICE_MIN)
    d_cnt = sum(1 for r in rs if W.online_grade(r['online_rate']) == 'D')
    c_cnt = sum(1 for r in rs if W.online_grade(r['online_rate']) == 'C')
    b_cnt = sum(1 for r in rs if W.online_grade(r['online_rate']) == 'B')
    worst = min(rs, key=lambda r: r['online_rate'])
    sec_bad = sum(1 for r in rs if r['pick_sec'] > 8.0)
    summary[m] = dict(days=n, tot_min=tot_min, avg_rate=round(avg, 4),
                      grade=W.online_grade(avg), d_days=d_cnt, c_days=c_cnt,
                      b_days=b_cnt, worst_date=worst['date'],
                      worst_rate=round(worst['online_rate'], 4),
                      orders=sum(r['orders'] for r in rs), sec_bad=sec_bad,
                      notes='；'.join(sorted({r['note'] for r in rs if r['note']})))

# 城市汇总
town = defaultdict(lambda: dict(mins=0, days=0, orders=0, merch=0))
for m, s in summary.items():
    c = W.M[m]['city']
    town[c]['mins'] += s['tot_min']; town[c]['days'] += s['days']
    town[c]['orders'] += s['orders']; town[c]['merch'] += 1
city_sum = {c: dict(merch=v['merch'], days=v['days'],
                    avg_rate=round(v['mins'] / (v['days'] * SERVICE_MIN), 4),
                    orders=v['orders']) for c, v in town.items()}

# ============ 附件01 商家在线状态台账 ============
wb = Workbook(); ws = wb.active; ws.title = '在线状态明细'
data = []
for r in ROWS:
    m = r['mid']
    data.append([m, W.M[m]['name'], W.CITIES[W.M[m]['city']], W.M[m]['home'],
                 r['date'], SERVICE_MIN, r['online_min'],
                 f"{r['online_rate']*100:.1f}%", r['orders'], r['pick_sec'],
                 W.online_grade(r['online_rate']), r['note'] or '—'])
W.style_sheet(ws,
    ['商家编号', '商家名称', '城市', '所在网格', '日期', '应在线时长(min)',
     '实际在线时长(min)', '在线率', '当日订单数', '平均接单时长(min)', '单日评级', '异常备注'],
    data, [9, 30, 9, 11, 12, 14, 15, 9, 11, 15, 9, 34],
    '朵芽同城速配 · 双11首周商家在线状态台账（2025-11-08~11-14，279条=40商家×在营日）',
    notes=['在线率=实际在线时长÷应在线时长720min（ONL-02）；单日评级阈值见附件02 ONL-03。',
           '应在线时段=每日10:00-22:00当地时间（履约时段，ONL-01）；14:00为当日达截单时间。',
           '上线日期晚于窗口首日的商家仅有在营日记录（如DA-08上线2025-11-09共6条）。',
           '异常备注来自履约系统人工/自动登记，空值以—表示。'],
    freeze=4, warn_col=11,
    warn_rows={i for i, r in enumerate(data, 1) if r[10] == 'D'})
ws2 = wb.create_sheet('城市×日汇总')
rows2 = []
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    for d in W.MONITOR_DAYS:
        rs = [r for r in ROWS if W.M[r['mid']]['city'] == c and r['date'] == d]
        if not rs: continue
        mins = sum(r['online_min'] for r in rs)
        dm = len(rs) * SERVICE_MIN
        rows2.append([W.CITIES[c], d, len(rs), mins, f"{mins/dm*100:.1f}%",
                      sum(r['orders'] for r in rs)])
W.style_sheet(ws2, ['城市', '日期', '在营商家数', '在线时长合计(min)', '城市在线率', '当日订单合计'],
    rows2, [10, 12, 12, 18, 11, 14],
    '分城市每日在线率与订单量汇总（双11首周）',
    notes=['城市在线率=当日全部在营商家在线时长合计÷（在营商家数×720min）。',
           '订单合计为本地速配当日达订单数（商家口径汇总）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_商家在线状态台账.xlsx'))

# ============ 附件02 在线率考核规则与阈值 ============
wb = Workbook(); ws = wb.active; ws.title = '考核规则'
W.style_sheet(ws, ['规则编号', '指标/规则', '计算口径', '阈值与动作'], [
    ['ONL-01', '应在线时段', '每日10:00-22:00当地时间，履约时段720min；上线当日不足720min按实际在营时段折算', '应在线时长基准=720min/日在营日'],
    ['ONL-02', '在线率', '实际在线时长(min)÷应在线时长720min', '核心指标，保留1位小数'],
    ['ONL-03', '单日评级', '按当日在线率分级', 'A≥95%正常；B[85%,95%)关注；C[70%,85%)预警；D<70%严重'],
    ['ONL-04', '周均在线率与周级评级', 'Σ实际在线时长÷(在营天数×720min)；周级评级阈值同ONL-03', '在营天数=窗口内上线日数（如DA-08为6天）'],
    ['ONL-05', 'D级处置', '单日评级D(<70%)当日18:00起暂停新派单，次日10:00复评恢复', '当日已接订单照常履约'],
    ['ONL-06', '周级处置', '周均评级D→暂停派单+24h整改通知；周均评级C→约谈+3日整改计划', '责任人=区域运营经理'],
    ['ONL-07', '连续预警', '连续2个在营日单日评级≤C，记连续预警并约谈店长', '约谈记录归档运营后台'],
    ['ONL-08', '效率异常', '平均接单时长>8min记为效率异常（当日）', '仅作标记，不改变在线率评级；连续3日记入履约考核'],
    ['ONL-09', '新店爬坡', '上线<14天商家单独标注"爬坡期"，周报中单列爬坡组', '爬坡期商家周均在线率目标≥80%，不参与城市均值排名'],
    ['ONL-10', '数据口径', '百分比一律标注分母；台账仅含在营日记录', '周报全部结论须可由附件01~04复算'],
], [10, 22, 56, 56],
    '朵芽同城速配 · 商家在线状态考核规则（ONL-01~ONL-10，双11首周适用）',
    notes=['应在线时段覆盖全部履约高峰（早高峰7-10点补货+晚高峰18-22点下单履约）。',
           '新店爬坡期定义：上线日期距窗口结束日不足14天（含）→LA-08/HO-07/PH-07/DA-07/DA-08等。',
           '在线率只衡量"有人值守可接单"，不直接等于履约完成率；订单与接单时长用于交叉验证。'])
wb.save(os.path.join(ATT, '附件02_在线率考核规则与阈值.xlsx'))

# ============ 附件03 双11首周分城市分网格需求 ============
wb = Workbook(); ws = wb.active; ws.title = '网格×日需求'
rows = []
for z in W.ZONE_ORDER:
    for d in W.PROMO_DAYS:
        rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], d.isoformat(),
                     W.zone_demand(z, d)])
W.style_sheet(ws, ['网格编码', '网格名称', '城市', '日期', '预测订单量'],
    rows, [10, 20, 9, 12, 12],
    '双11首周（2025-11-08~11-14）分网格当日达订单预测（140行=20网格×7天）',
    notes=['预测订单量=网格基线日均×大促日系数（系数见附件04大促日历）；11-11为峰值日系数3.10。',
           '本地速配SKU范围=纸尿裤/湿巾/奶瓶/床品/洗护等快消品；大件不走当日达。',
           '预测供运营侧做运力与在线保障预案，不代表实际订单（实际见附件01订单列）。'],
    freeze=4)
ws2 = wb.create_sheet('城市汇总')
rows2 = []
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    zs = [z for z in W.ZONE_ORDER if W.ZONES[z][0] == c]
    for d in W.PROMO_DAYS:
        rows2.append([W.CITIES[c], d.isoformat(), sum(W.zone_demand(z, d) for z in zs),
                      round(sum(W.zone_demand(z, d) for z in zs) / len(zs), 1)])
W.style_sheet(ws2, ['城市', '日期', '预测订单合计', '网格日均'],
    rows2, [10, 12, 14, 11],
    '分城市每日预测订单合计（双11首周）',
    notes=['城市预测合计=辖区4网格预测订单之和；网格日均=合计÷4。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_双11首周分城市分网格需求.xlsx'))

# ============ 附件04 商家档案与履约能力 ============
wb = Workbook(); ws = wb.active; ws.title = '商家档案'
rows = []
for m in W.MERCHANT_ORDER:
    mm = W.M[m]
    rows.append([m, mm['name'], W.CITIES[mm['city']], mm['home'], mm['shop'],
                 mm['radius'], mm['cap'], mm['tier'], mm['onboard'], mm['score'],
                 '、'.join(mm['cats']), len(W.eligible_zones_of(m))])
W.style_sheet(ws,
    ['商家编号', '商家名称', '城市', '所在网格', '仓型', '签约配送半径(km)',
     '日履约能力(单/日)', '层级', '上线日期', '履约评分', '在售类目组', '可履约网格数'],
    rows, [9, 30, 9, 11, 14, 15, 16, 8, 12, 10, 30, 12],
    '朵芽同城速配 · 本地合作商家档案（40家，双11首周在营口径）',
    notes=['日履约能力=系统标称日拣货+配送上限；履约评分=近30天履约时效/妥投率综合分（0-100）。',
           '可履约网格数=半径覆盖∩类目匹配∩在营口径下的网格数（配置口径见配送范围方案）。',
           '层级：头部=日均单量>300且评分≥90；成长=稳定运营商家；新店=上线<60天。'],
    freeze=4)
ws2 = wb.create_sheet('大促日历与口径')
W.style_sheet(ws2, ['项目', '内容'], [
    ['计划名称', '朵芽同城速配 Local Express（2025-10-15上线试点）'],
    ['服务承诺', '当日达：每日14:00截单，22:00前送达；覆盖耗材/喂养/家居/洗护快消品'],
    ['履约时段', '每日10:00-22:00当地时间（应在线720min/日）'],
    ['监控窗口', '双11首周 2025-11-08 ~ 2025-11-14（7天）'],
    ['报告基准', '2025-11-15 周一复盘（窗口已结束）'],
    ['大促日系数', '11-08:1.55 / 11-09:1.75 / 11-10:1.85 / 11-11:3.10 / 11-12:2.55 / 11-13:2.35 / 11-14:2.20'],
    ['在营判定', '商家上线日期≤当日即在营；台账仅含在营日记录'],
], [16, 90], '计划与口径说明', freeze=4)
wb.save(os.path.join(ATT, '附件04_商家档案与履约能力.xlsx'))

# ============ derived.json ============
derived = dict(
    window=W.MONITOR_DAYS, service_min=SERVICE_MIN,
    summary=summary, city=city_sum,
    grade_counts={g: sum(1 for s in summary.values() if s['grade'] == g)
                  for g in 'ABCD'},
    totals=dict(merchants=len(summary), merchant_days=sum(s['days'] for s in summary.values()),
                online_min=sum(s['tot_min'] for s in summary.values()),
                orders=sum(s['orders'] for s in summary.values()),
                sec_bad_days=sum(s['sec_bad'] for s in summary.values())),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print('grade_counts:', derived['grade_counts'])
print('totals:', derived['totals'])
for c, v in city_sum.items():
    print(c, v)
