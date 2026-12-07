#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056601129062159 · 交付物《双11首周本地速配商家在线状态监控周报》.xlsx 生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave57_common as W
from openpyxl import Workbook
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056601129062159'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
summary = der['summary']; city = der['city']
GRADE_ORDER = {'D': 0, 'C': 1, 'B': 2, 'A': 3}
GRADE_NAME = {'A': '正常', 'B': '关注', 'C': '预警', 'D': '严重'}

wb = Workbook()

# ============ Sheet1 监控总览 ============
ws = wb.active; ws.title = '监控总览'
rows = []
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    ms = [m for m in W.MERCHANT_ORDER if W.M[m]['city'] == c]
    ss = [summary[m] for m in ms]
    n_days = sum(s['days'] for s in ss)
    tot_min = sum(s['tot_min'] for s in ss)
    rate = tot_min / (n_days * der['service_min'])
    gd = W.online_grade(rate)
    rows.append([W.CITIES[c], len(ms), n_days, f"{rate*100:.1f}%", GRADE_NAME[gd],
                 sum(s['orders'] for s in ss),
                 sum(s['d_days'] for s in ss), sum(s['c_days'] for s in ss),
                 sum(s['sec_bad'] for s in ss)])
rows.append(['合计', der['totals']['merchants'], der['totals']['merchant_days'],
             f"{der['totals']['online_min']/(der['totals']['merchant_days']*der['service_min'])*100:.1f}%", '—',
             der['totals']['orders'],
             sum(s['d_days'] for s in summary.values()),
             sum(s['c_days'] for s in summary.values()),
             der['totals']['sec_bad_days']])
W.style_sheet(ws,
    ['城市', '商家数', '在营商家日', '城市在线率', '城市评级', '当周订单合计',
     '单日D级天数', '单日C级天数', '接单时长异常天数'],
    rows, [10, 8, 12, 11, 10, 14, 12, 12, 16],
    '双11首周（2025-11-08~11-14）分城市在线状态监控总览',
    notes=['城市在线率=Σ商家在线时长÷(Σ在营商家日×720min)（ONL-02/ONL-04口径）。',
           '单日D级天数=该市全部商家当日评级D(<70%)的天数合计；C级同理。',
           'DAL城市在线率89.3%为五城最低，受DA-08(61.8%)、DA-07(78.9%)两家新店拖累；峰值日11-11 DAL在线率83.6%亦为五城最低。',
           'NYC在线率95.3%最高；峰值日11-11订单1,448单为五城最多且在线率96.0%达标，但NY-08(82.4%C级)需关注。'],
    freeze=4, warn_col=5, warn_rows={4})

# ============ Sheet2 商家周度评级 ============
ws2 = wb.create_sheet('商家周度评级')
rows = []
for m in sorted(W.MERCHANT_ORDER, key=lambda x: (GRADE_ORDER[summary[x]['grade']], summary[x]['avg_rate'])):
    s = summary[m]
    mm = W.M[m]
    action = {'D': '暂停派单+24h整改（ONL-06）',
              'C': '约谈+3日整改计划（ONL-06）',
              'B': '关注，连续预警核查（ONL-07）',
              'A': '常规监控'}[s['grade']]
    rows.append([m, mm['name'], W.CITIES[mm['city']], s['days'], s['tot_min'],
                 f"{s['avg_rate']*100:.1f}%", GRADE_NAME[s['grade']],
                 f"{s['worst_rate']*100:.1f}%({s['worst_date'][5:]})",
                 s['d_days'], s['c_days'], s['orders'], s['sec_bad'], action])
W.style_sheet(ws2,
    ['商家编号', '商家名称', '城市', '在营天数', '在线时长合计(min)', '周均在线率',
     '周级评级', '最差单日', 'D级天数', 'C级天数', '当周订单', '接单时长异常天数', '处置建议'],
    rows, [9, 30, 9, 9, 15, 11, 10, 14, 9, 9, 10, 15, 30],
    '40家商家双11首周在线率周度评级（按评级升序、周均率升序）',
    notes=['周均在线率=Σ在线时长÷(在营天数×720min)；在营天数=窗口内上线日数（DA-08为6天）。',
           '周级评级阈值同ONL-03：A≥95%/B[85%,95%)/C[70%,85%)/D<70%。',
           'D级2家：DA-08(61.8%)、HO-07(68.2%)；C级6家：PH-07/LA-08/DA-07/NY-08/LA-04/PH-06。',
           '爬坡期商家（上线≥2025-11-01、距窗口结束<14天，共19家）单独标注，周均目标≥80%（ONL-09）。'],
    freeze=4, warn_col=7,
    warn_rows={i for i, r in enumerate(rows, 1) if r[6] in ('严重', '预警')})

# ============ Sheet3 单日明细（城市×日） ============
ws3 = wb.create_sheet('城市×日在线率')
rows = []
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    for d in der['window']:
        rs = [r for r in W.online_rows() if W.M[r['mid']]['city'] == c and r['date'] == d]
        if not rs: continue
        mins = sum(r['online_min'] for r in rs); dm = len(rs) * der['service_min']
        d_cnt = sum(1 for r in rs if W.online_grade(r['online_rate']) == 'D')
        rows.append([W.CITIES[c], d, len(rs), f"{mins/dm*100:.1f}%",
                     sum(r['orders'] for r in rs), d_cnt])
W.style_sheet(ws3, ['城市', '日期', '在营商家数', '城市在线率', '当日订单合计', '当日D级商家数'],
    rows, [10, 12, 12, 12, 14, 14],
    '分城市每日在线率与订单量（双11首周）',
    notes=['11-11峰值日系数3.10，订单量最高；全周最低城市日为DAL 11-12在线率80.9%。',
           '城市在线率=当日在营商家在线时长合计÷(在营商家数×720min)。'],
    freeze=4, warn_col=4, warn_rows={i for i, r in enumerate(rows, 1) if float(r[3].rstrip('%')) < 90})

# ============ Sheet4 异常与处置清单 ============
ws4 = wb.create_sheet('异常与处置清单')
rows = []
for m in sorted(W.MERCHANT_ORDER, key=lambda x: summary[x]['avg_rate']):
    s = summary[m]
    if s['grade'] in ('C', 'D'):
        mm = W.M[m]
        rows.append([m, mm['name'], W.CITIES[mm['city']], s['grade'],
                     f"{s['avg_rate']*100:.1f}%", s['days'],
                     f"{s['worst_rate']*100:.1f}%({s['worst_date'][5:]})",
                     s['d_days'], s['c_days'], s['sec_bad'],
                     s['notes'] if s['notes'] != '' else '—',
                     '暂停派单+24h整改并约谈店长' if s['grade'] == 'D'
                     else '约谈+3日整改计划，重点补晚班人力'])
W.style_sheet(ws4,
    ['商家编号', '商家名称', '城市', '周级评级', '周均在线率', '在营天数', '最差单日',
     'D级天数', 'C级天数', '接单时长异常天数', '系统异常备注', '处置建议'],
    rows, [9, 30, 9, 10, 11, 9, 14, 9, 9, 16, 34, 34],
    '需处置商家清单（周级评级C/D共8家）',
    notes=['DA-08周均61.8%为全周最低，新店爬坡期系统对接+拣货人手不足；HO-07周均68.2%，11-11单日47.2%触发ONL-05暂停派单。',
           'LA-08/PH-07均为11-08上线爬坡新店，LA-08周均78.9%、PH-07周均74.9%，爬坡目标80%均未达标。',
           'DA-01为唯一B级边缘大店：11-12履约系统故障单日65.0%触发ONL-05，当日订单152单（前一日峰值353单），故障时段派单已自动切换备选商家。'],
    freeze=4, warn_col=4, warn_rows={i for i, r in enumerate(rows, 1) if r[3] == 'D'})

# ============ Sheet5 口径说明 ============
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '说明'], [
    ['报告名称', '双11首周本地速配商家在线状态监控周报（2025-11-08~11-14）'],
    ['数据来源', '附件01在线状态台账279条（40商家×在营日）、附件02规则ONL-01~10、附件03需求预测、附件04商家档案'],
    ['在线率口径', '实际在线时长÷应在线时长720min/日在营日（ONL-01/02）'],
    ['周均口径', 'Σ在线时长÷(在营天数×720min)；在营天数=窗口内上线日数（ONL-04）'],
    ['评级口径', '单日与周级同阈值：A≥95%/B[85%,95%)/C[70%,85%)/D<70%（ONL-03）'],
    ['周级结果', 'A级24家/B级8家/C级6家/D级2家；合计40家279个在营商家日'],
    ['效率异常', '平均接单时长>8min记异常（ONL-08），全周共19个商家日'],
    ['需求参照', '双11首周预测订单合计47,063单（20网格×7天，附件03），商家实际完成订单28,453单（附件01，在营时长与接单能力约束下达成率约60%）'],
], [16, 100], '口径与数据说明', freeze=4)

wb.save(os.path.join(DEL, '双11首周本地速配商家在线状态监控周报（2025-11-08~11-14）.xlsx'))
print('deliverable saved')
