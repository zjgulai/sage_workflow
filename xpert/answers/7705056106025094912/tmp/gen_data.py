#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056106025094912 · 即时配送调度监控工作流/预测区域即时订单量
场景：棉朵BloomBaby「棉朵闪送」同城即配试点（杭州/上海/成都三城前置仓，
耗材白名单，7个2h时段08:00-22:00）。双11首日2025-11-08（周六）区域即时订单量
预测与骑手运力测算，供排班与运力准备。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算（crc32哈希噪声），可由附件复算。
"""
import json, os, sys, zlib, math
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave24_common import INSTANT_CITIES, SLOTS, INSTANT_SKUS, RIDER_SLOT_CAPACITY

BASE = '/Users/pray/project/xpert/answers/7705056106025094912'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = lambda s: date.fromisoformat(s)
FORECAST_DATE = D('2025-11-08')          # 双11首日·周六
HIST_START, HIST_END = D('2025-10-11'), D('2025-11-07')   # 近28天
CITIES = ['杭州', '上海', '成都']
SLOT_IDS = [s[1] for s in SLOTS]        # T1..T7

# ============ 附件01 数据源：履约规则常量 ============
PROMISE_H = 3          # 同城3小时达（跨区4小时）
CUTOFF = '22:00'       # 前一日截单

# ============ 附件02 数据源：历史即时订单流水 ============
# 城市×时段 工作日基准（周一至周五均值，单/2h时段）
CITY_SLOT_BASE = {
 '杭州': [12, 18, 26, 24, 30, 34, 22],
 '上海': [16, 24, 34, 30, 38, 44, 28],
 '成都': [9,  14, 20, 18, 24, 28, 18],
}
DOW_FACTOR = {0: 1.00, 1: 1.00, 2: 1.00, 3: 1.00, 4: 1.05, 5: 1.45, 6: 1.20}  # Mon..Sun

def noise(d, city, slot):
    """确定性噪声 [0.88,1.12]"""
    h = zlib.crc32(f'{d.isoformat()}|{city}|{slot}'.encode()) % 1000
    return 0.88 + (h / 999.0) * 0.24

HIST = {}   # (date, city, slot_idx) -> orders
for i in range((HIST_END - HIST_START).days + 1):
    d = HIST_START + timedelta(days=i)
    for city in CITIES:
        for si, slot in enumerate(SLOTS):
            base = CITY_SLOT_BASE[city][si][1] if isinstance(CITY_SLOT_BASE[city][si], tuple) else CITY_SLOT_BASE[city][si]
            v = base * DOW_FACTOR[d.weekday()] * noise(d, city, slot[1])
            HIST[(d, city, slot[1])] = max(1, int(round(v)))

# ============ 附件05 数据源：双11活动与外部日历 ============
# (日期, 活动主题, 杭州系数, 上海系数, 成都系数, 天气备注)
CAL = [
 ('2025-10-20','双11预售开启',1.00,1.00,1.00,'常态天气'),
 ('2025-10-31','预售尾款日',1.00,1.00,1.00,'常态天气'),
 ('2025-11-01','双11开门红',1.05,1.05,1.05,'杭州小雨/上海晴/成都多云'),
 ('2025-11-08','开门红大促首日',1.40,1.50,1.35,'杭州小雨/上海晴/成都多云'),
 ('2025-11-09','开门红大促次日',1.45,1.55,1.40,'杭州小雨/上海晴/成都多云'),
 ('2025-11-11','加购日',1.50,1.60,1.45,'杭州阴/上海晴/成都小雨'),
 ('2025-11-12','支付高峰日',1.55,1.65,1.50,'杭州阴/上海晴/成都小雨'),
 ('2025-11-15','大促常态日',1.35,1.45,1.30,'杭州晴/上海晴/成都多云'),
 ('2025-11-18','双11收官日',1.30,1.40,1.25,'杭州晴/上海晴/成都多云'),
 ('2025-11-21','双11结束',1.20,1.30,1.15,'杭州晴/上海晴/成都多云'),
]
FACTOR = {r[0]: {'杭州': r[2], '上海': r[3], '成都': r[4]} for r in CAL}
FACTOR = {D(k): v for k, v in FACTOR.items()}

# ============ 附件03 数据源：区域站点与运力基线 ============
# city×slot 在岗骑手数（同时段在岗，含兼职峰值补充）与前置仓发货能力
ON_DUTY = {
 '杭州': {'T1': 4, 'T2': 5, 'T3': 7, 'T4': 6, 'T5': 7, 'T6': 8, 'T7': 6},
 '上海': {'T1': 5, 'T2': 6, 'T3': 8, 'T4': 7, 'T5': 9, 'T6': 10, 'T7': 7},
 '成都': {'T1': 3, 'T2': 4, 'T3': 5, 'T4': 4, 'T5': 5, 'T6': 6, 'T7': 4},
}
DEPOT_CAP = {'杭州': 90, '上海': 120, '成都': 70}   # 前置仓发货能力 单/2h时段

def half_up(x):
    return int(math.floor(x + 0.5))

# ============ 预测计算（FR-01~06） ============
# 近4个同星期几：预测日2025-11-08为周六 → 10-11/10-18/10-25/11-01
SATDAYS = [HIST_START + timedelta(days=i) for i in range(28)
           if (HIST_START + timedelta(days=i)).weekday() == FORECAST_DATE.weekday()]
assert len(SATDAYS) == 4, SATDAYS

def baseline(city, slot):
    """FR-02：近4个同星期几该城同时段订单均值"""
    return sum(HIST[(d, city, slot)] for d in SATDAYS) / 4.0

def slot_max(city, slot):
    return max(HIST[(d, city, slot)] for d in SATDAYS)

FORECAST = {}   # (city, slot) -> dict
for city in CITIES:
    for slot in SLOT_IDS:
        base = baseline(city, slot)
        factor = FACTOR[FORECAST_DATE][city]
        pred = half_up(base * factor)
        cap = half_up(slot_max(city, slot) * 1.6)   # FR-06 截断上限
        truncated = pred > cap
        if truncated:
            pred = cap
        need = math.ceil(pred / RIDER_SLOT_CAPACITY)
        on = ON_DUTY[city][slot]
        gap = need - on
        FORECAST[(city, slot)] = dict(city=city, slot=slot, base=base, factor=factor,
                                      pred=pred, cap=cap, truncated=truncated,
                                      need=need, on=on, gap=gap)

# 汇总
for city in CITIES:
    rows = [FORECAST[(city, s)] for s in SLOT_IDS]
    print(city, '日预测', sum(r['pred'] for r in rows), '骑手需求', sum(r['need'] for r in rows),
          '在岗', sum(r['on'] for r in rows), '净缺口', sum(r['gap'] for r in rows),
          '截断', sum(1 for r in rows if r['truncated']))
    for r in rows:
        print('  ', r['slot'], 'base', round(r['base'],2), 'x', r['factor'], '=', r['pred'],
              'need', r['need'], 'on', r['on'], 'gap', r['gap'])

total_pred = sum(r['pred'] for r in FORECAST.values())
total_gap = sum(r['gap'] for r in FORECAST.values())
print('TOTAL pred', total_pred, 'gap', total_gap)

# ============ 附件01 即配服务范围与履约规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '履约规则'
write_title(ws, '棉朵BloomBaby · 「棉朵闪送」同城即配服务 · 附件01 服务范围与履约规则（2025-11版）', 4)
ws.append([]); ws.append(['规则编号','规则内容','适用范围','权威参数'])
style_header(ws, ws.max_row, 4)
rules = [
 ['IF-01','服务城市与前置仓','杭州/上海/成都三城前置仓覆盖城区；仓点见附件03','杭州文三路/上海静安/成都高新'],
 ['IF-02','履约时段','每日08:00-22:00共7个2小时履约时段','T1 08-10/T2 10-12/T3 12-14/T4 14-16/T5 16-18/T6 18-20/T7 20-22'],
 ['IF-03','承诺时效','下单后3小时内送达（同区）；跨区4小时达；大促期间时效不变','超时单计入SLA违约'],
 ['IF-04','SKU白名单','仅高频耗材/喂养小件可即配；大件（婴儿车/床垫/安全座椅/辅食机/水壶）不在白名单','白名单14个SKU见下方清单'],
 ['IF-05','截单时间','前一日22:00前置仓截单，截单后订单顺延至次日首个可履约时段','双11期间截单时间不变'],
 ['IF-06','骑手产能','单骑手每2小时履约时段可完成8单；同时在途上限4单','产能口径见附件04 FR-05'],
 ['IF-07','大促说明','双11期间（11-08~11-21）订单量预计显著高于常态，须按附件04预测规则提前测算运力','活动系数见附件05'],
]
for r in rules: ws.append(r)
autowidth(ws, [10, 60, 26, 44]); wrap_all(ws, 4)
ws2 = wb.create_sheet('SKU白名单')
write_title(ws2, '即配SKU白名单（14个高频耗材/喂养小件）', 5)
ws2.append([]); ws2.append(['SKU编码','商品名称','一级类目','销售单位','说明'])
style_header(ws2, ws2.max_row, 5)
from wave24_common import name, unit
for c in INSTANT_SKUS:
    ws2.append([c, name(c), '—', unit(c), '高频复购耗材，前置仓常备安全库存'])
autowidth(ws2, [10, 20, 10, 10, 40]); wrap_all(ws2, 4)
wb.save(os.path.join(ATT, '附件01_即配服务范围与履约规则.xlsx'))

# ============ 附件02 历史即时订单流水 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史订单流水'
write_title(ws, '棉朵BloomBaby · 附件02 即配历史订单流水（2025-10-11~11-07，日×城市×时段）', 6)
ws.append([]); ws.append(['日期','星期','城市','时段','时段区间','即时订单量(单)'])
style_header(ws, ws.max_row, 6)
WEEK = ['周一','周二','周三','周四','周五','周六','周日']
for i in range((HIST_END - HIST_START).days + 1):
    d = HIST_START + timedelta(days=i)
    for city in CITIES:
        for slot in SLOT_IDS:
            ws.append([d.isoformat(), WEEK[d.weekday()], city, slot,
                       dict((s[1], s[0]) for s in SLOTS)[slot], HIST[(d, city, slot)]])
autowidth(ws, [12, 8, 8, 8, 14, 14])
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['统计窗口','2025-10-11~11-07共28天；双11预热期（10-20起）订单量未显著抬升，即配以现货耗材为主'],
 ['粒度','日×城市×2小时履约时段；订单量=该时段内支付成功的即时配送订单数（单）',
  ],
 ['城市','杭州/上海/成都三城前置仓覆盖城区；不含跨城/大件订单'],
 ['数据来源','即配订单系统+前置仓WMS对账，退款单已剔除'],
 ['数据局限','历史数据为常态+预热期混合口径；双11首日实际可能含预售尾款转化脉冲，预测已用活动系数修正'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件02_历史即时订单流水.xlsx'))

# ============ 附件03 区域站点与运力基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '运力基线'
write_title(ws, '棉朵BloomBaby · 附件03 区域站点与运力基线（2025-11常态排班）', 6)
ws.append([]); ws.append(['城市','前置仓','时段','时段区间','在岗骑手数(人)','前置仓发货能力(单/时段)'])
style_header(ws, ws.max_row, 6)
for city in CITIES:
    for slot in SLOT_IDS:
        ws.append([city, INSTANT_CITIES[city]['站点'], slot,
                   dict((s[1], s[0]) for s in SLOTS)[slot], ON_DUTY[city][slot], DEPOT_CAP[city]])
autowidth(ws, [8, 22, 8, 14, 16, 20])
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['在岗骑手数','同时段在岗骑手数（含平台众包兼职峰值补充），常态排班口径；双11需按预测缺口临时增援'],
 ['前置仓发货能力','该时段前置仓可拣货发出的订单上限，用于校验拣货瓶颈（本预测窗口内均不构成瓶颈）'],
 ['骑手产能','单骑手每2小时履约时段可完成8单（附件01 IF-06），同时在途上限4单'],
 ['数据基准','常态排班基线，未含双11增援预案'],
]:
    ws2.append(r)
autowidth(ws2, [16, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件03_区域站点与运力基线.xlsx'))

# ============ 附件04 预测规则与口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预测规则FR'
write_title(ws, '棉朵BloomBaby · 附件04 即配订单量预测规则与口径（FR-01~06）', 4)
ws.append([]); ws.append(['规则编号','规则名称','规则内容','权威参数/口径'])
style_header(ws, ws.max_row, 4)
fr = [
 ['FR-01','预测对象','预测2025-11-08（双11首日·周六）杭州/上海/成都三城×7个履约时段（T1~T7）的即时订单量','预测粒度=城市×时段；另需输出城市日合计'],
 ['FR-02','基准值','基准值=近4个同星期几（2025-10-11/10-18/10-25/11-01四个周六）该城市该时段日订单量均值','同星期几对齐，剔除星期效应；分母=4个同星期几样本'],
 ['FR-03','活动系数','预测订单量=基准值×城市活动系数；系数按附件05双11活动日历取值','2025-11-08系数：杭州1.40/上海1.50/成都1.35'],
 ['FR-04','取整规则','预测订单量=round(基准值×系数)四舍五入取整（0.5进位）；城市日预测合计=该城7时段预测之和','与Excel ROUND函数一致'],
 ['FR-05','骑手需求测算','骑手需求=⌈预测订单量÷8⌉（单骑手每时段8单）；运力缺口=骑手需求−在岗骑手数（附件03）；缺口>0需增援，<0为富余','缺口按时段计算，正负号保留'],
 ['FR-06','截断规则','若预测值>该城该时段历史4周六最大值×1.6，则截断至该上限并标注"已截断"','防止系数叠加导致预测失真；截断值=⌈最大值×1.6⌉四舍五入'],
]
for r in fr: ws.append(r)
autowidth(ws, [10, 20, 90, 50]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件04_预测规则与口径.xlsx'))

# ============ 附件05 双11活动与外部日历 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动日历'
write_title(ws, '棉朵BloomBaby · 附件05 双11活动与外部因素日历（即配视角）', 7)
ws.append([]); ws.append(['日期','星期','活动主题','杭州系数','上海系数','成都系数','天气/备注'])
style_header(ws, ws.max_row, 7)
WEEK = ['周一','周二','周三','周四','周五','周六','周日']
for r in CAL:
    d = D(r[0])
    ws.append([r[0], WEEK[d.weekday()], r[1], r[2], r[3], r[4], r[5]])
autowidth(ws, [12, 8, 18, 10, 10, 10, 30]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['系数口径','城市系数=该城当日即时订单量相对常态基准的放大倍数，由供应链中心结合历史大促与营销计划测算'],
 ['系数来源','杭州1.40/上海1.50/成都1.35为2025-11-08（开门红大促首日）取值；上海系数最高因大促投放与门店活动最密集'],
 ['天气影响','雨天抑制即时配送需求约5-10%（已含在系数内，不再单独调整）；三城天气见备注列'],
 ['适用范围','系数仅适用于附件04 FR-03预测；常态期（非大促日）系数=1.00'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件05_双11活动与外部日历.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '订单量预测总表'
write_title(ws, '棉朵BloomBaby · 2025-11-08区域即时订单量预测与运力测算表（双11首日·周六）', 11)
ws.append([]); ws.append(['城市','时段','时段区间','基准值(4周六均值)','活动系数','预测订单量(单)',
                          '骑手需求(人·时段)','在岗骑手(人)','运力缺口','是否截断','备注'])
style_header(ws, ws.max_row, 11)
for city in CITIES:
    for slot in SLOT_IDS:
        r = FORECAST[(city, slot)]
        ws.append([city, slot, dict((s[1], s[0]) for s in SLOTS)[slot],
                   round(r['base'], 2), r['factor'], r['pred'], r['need'], r['on'],
                   r['gap'], '是' if r['truncated'] else '否',
                   '需增援' if r['gap'] > 0 else ('富余' if r['gap'] < 0 else '持平')])
# 合计行
ws.append(['合计', '—', '—', '—', '—', total_pred, sum(r['need'] for r in FORECAST.values()),
           sum(r['on'] for r in FORECAST.values()), total_gap, '—', '—'])
autowidth(ws, [8, 8, 14, 16, 10, 14, 16, 12, 10, 10, 10])
wrap_all(ws, 4)
ws2 = wb.create_sheet('城市汇总')
write_title(ws2, '分城市预测汇总', 9)
ws2.append([]); ws2.append(['城市','日预测订单量(单)','时段预测合计校验','骑手需求合计(人·时段)',
                           '在岗骑手合计(人·时段)','运力缺口合计','需增援时段数','前置仓发货能力校验','结论'])
style_header(ws2, ws2.max_row, 9)
for city in CITIES:
    rows = [FORECAST[(city, s)] for s in SLOT_IDS]
    pred_sum = sum(r['pred'] for r in rows)
    need_sum = sum(r['need'] for r in rows); on_sum = sum(r['on'] for r in rows)
    gap_sum = sum(r['gap'] for r in rows)
    n_gap = sum(1 for r in rows if r['gap'] > 0)
    peak = max(rows, key=lambda r: r['pred'])
    concl = f"预测峰值{peak['slot']}({peak['pred']}单)；缺口{gap_sum}人·时段，需增援{n_gap}个时段"
    ws2.append([city, pred_sum, pred_sum, need_sum, on_sum, gap_sum, n_gap,
                f"发货能力{DEPOT_CAP[city]}单/时段，峰值{peak['pred']}单不构成瓶颈", concl])
ws2.append(['三城合计', total_pred, total_pred,
            sum(r['need'] for r in FORECAST.values()), sum(r['on'] for r in FORECAST.values()),
            total_gap, sum(1 for r in FORECAST.values() if r['gap'] > 0), '—', '—'])
autowidth(ws2, [10, 16, 16, 20, 20, 14, 14, 40, 50])
wrap_all(ws2, 4)
ws3 = wb.create_sheet('规则与口径说明')
write_title(ws3, '预测规则与口径说明', 2)
ws3.append([]); ws3.append(['项目','说明'])
style_header(ws3, ws3.max_row, 2)
for r in [
 ['预测对象','2025-11-08（双11首日·周六）三城×7时段即时订单量（FR-01）'],
 ['基准口径','近4个同星期六（10-11/10-18/10-25/11-01）同时段均值，分母=4（FR-02）'],
 ['系数口径','城市系数取附件05：杭州1.40/上海1.50/成都1.35（FR-03）'],
 ['取整口径','round四舍五入（0.5进位），与Excel ROUND一致（FR-04）'],
 ['运力口径','骑手需求=⌈预测÷8⌉；缺口=需求−在岗；8单/骑手/2h时段（FR-05）'],
 ['截断口径','预测>历史4周六最大值×1.6则截断（FR-06）；本窗口无时段触发截断' if not any(r['truncated'] for r in FORECAST.values()) else '存在截断时段见备注列'],
 ['数据局限','①预售尾款转化脉冲可能使首日超常态系数，建议次日按FR规则滚动复核；②骑手需求为时段并发口径，同一骑手跨时段复用不重复计；③前置仓发货能力本窗口内不构成瓶颈'],
]:
    ws3.append(r)
autowidth(ws3, [14, 100]); wrap_all(ws3, 3)
wb.save(os.path.join(DEL, '2025-11-08区域即时订单量预测与运力测算表.xlsx'))

# ============ derived.json ============
derived = dict(
    hist={f'{d.isoformat()}|{c}|{s}': HIST[(d, c, s)] for (d, c, s) in HIST},
    satdays=[d.isoformat() for d in SATDAYS],
    forecast=[{k: (round(v, 4) if isinstance(v, float) else v) for k, v in r.items()} for r in FORECAST.values()],
    on_duty=ON_DUTY, depot_cap=DEPOT_CAP, factors={k.isoformat(): v for k, v in FACTOR.items()},
    totals=dict(pred=total_pred, need=sum(r['need'] for r in FORECAST.values()),
                on=sum(r['on'] for r in FORECAST.values()), gap=total_gap,
                n_gap_slots=sum(1 for r in FORECAST.values() if r['gap'] > 0)),
    city_totals={c: dict(pred=sum(FORECAST[(c, s)]['pred'] for s in SLOT_IDS),
                        need=sum(FORECAST[(c, s)]['need'] for s in SLOT_IDS),
                        on=sum(FORECAST[(c, s)]['on'] for s in SLOT_IDS),
                        gap=sum(FORECAST[(c, s)]['gap'] for s in SLOT_IDS),
                        n_gap=sum(1 for s in SLOT_IDS if FORECAST[(c, s)]['gap'] > 0)) for c in CITIES},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
