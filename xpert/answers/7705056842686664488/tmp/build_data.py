#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056842686664488 · 商家分层经营工作流/计算商家经营指标
场景：朵芽母婴跨境平台 Dooya 商家运营组，2025-11-01 月度商家分层复核。
对28家签约商家计算经营指标并按 MT-01~10 分层规则定级，输出
《商家经营指标与分层结果表》。生成 attachments(5份) + deliverables + tmp/derived.json。
商家身份沿用 tmp/merchant_pool.py 共享商家池（28家）。
"""
import json, os, sys, random
from datetime import date
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from merchant_pool import MERCHANTS, M, VT_NAMES  # noqa: E402
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = date(2025, 11, 1)
PLATFORM = '朵芽母婴跨境平台 Dooya'

# ============ 类目客单价（平台口径 USD/单） ============
def cat_aov(cat):
    if '纸尿裤' in cat or '湿巾' in cat: return 68.0
    if '奶粉' in cat: return 95.0 if cat == '奶粉' else 88.0
    if '孕产' in cat: return 78.0
    if '喂养' in cat: return 58.0 if '辅食' in cat else 62.0
    if '家居' in cat or '床品' in cat: return 98.0 if '床品' in cat else (48.0 if '清洁' in cat else 105.0)
    if '玩具' in cat: return 46.0 if '早教' in cat else 52.0
    if '日用品' in cat: return 55.0
    if '服饰' in cat or '寝具' in cat: return 66.0 if '寝具' in cat else 64.0
    if '健康' in cat: return 85.0
    if '洗护' in cat or '护肤' in cat: return 42.0 if '护肤' in cat else 45.0
    return 82.0

# ============ 经营指标生成 ============
# 显式覆盖：(mid -> dict) 关键商家指标手工设定；其余 seeded
OVERRIDE = {
 'M-1002': dict(refund=0.060, ontime=0.97, mom=0.18, new=9, login=27),   # S头部
 'M-1001': dict(refund=0.090, ontime=0.94, mom=0.08, new=7, login=24),   # A（积分12>10、退款>8%）
 'M-1003': dict(refund=0.095, ontime=0.93, mom=0.05, new=6, login=22),   # A（298k<300k、积分15边界）
 'M-1016': dict(refund=0.070, ontime=0.96, mom=0.12, new=11, login=28),  # A（积分11>10）
 'M-1007': dict(refund=0.080, ontime=0.95, mom=-0.06, new=8, login=25),  # C红线：积分25
 'M-1008': dict(refund=0.140, ontime=0.89, mom=-0.32, new=3, login=12),  # C红线：积分30+退款14%+环比-32%
 'M-1011': dict(refund=0.110, ontime=0.92, mom=-0.04, new=5, login=20),  # C红线：积分22
 'M-1013': dict(refund=0.100, ontime=0.87, mom=0.03, new=6, login=21),   # C红线：履约87%<88%（积分14不触发）
 'M-1014': dict(refund=0.120, ontime=0.91, mom=0.22, new=10, login=18),  # C红线：积分40（新店不免除）
 'M-1018': dict(refund=0.130, ontime=0.90, mom=-0.10, new=4, login=14),  # C红线：积分28
 'M-1020': dict(refund=0.160, ontime=0.90, mom=-0.15, new=2, login=9),   # C红线：积分35+退款16%
 'M-1023': dict(refund=0.070, ontime=0.95, mom=-0.05, new=8, login=23),  # C红线：积分45（指标正常但违规高）
 'M-1025': dict(refund=0.165, ontime=0.91, mom=-0.05, new=5, login=19),  # C红线：退款16.5%（积分18不触发）
 'M-1026': dict(refund=0.115, ontime=0.90, mom=-0.08, new=4, login=15),  # C红线：积分33
 'M-1027': dict(refund=0.120, ontime=0.92, mom=0.02, new=6, login=17),   # C红线：积分24
 'M-1004': dict(refund=0.085, ontime=0.95, mom=0.10, new=8, login=26),   # B（96k差$4k未达A线）
 'M-1006': dict(refund=0.095, ontime=0.93, mom=0.06, new=7, login=24),   # B（积分18边界）
 'M-1022': dict(refund=0.100, ontime=0.92, mom=0.07, new=9, login=23),   # B（积分19边界）
 'M-1028': dict(refund=0.090, ontime=0.94, mom=0.04, new=6, login=22),   # B（入驻184天刚超新店线）
}
rng = random.Random(20251101)
metrics = {}
for mid, name, cat, tier0, join, pts, gmv, hist in MERCHANTS:
    aov = cat_aov(cat)
    if mid in OVERRIDE:
        o = OVERRIDE[mid]
    else:
        o = dict(refund=round(rng.uniform(0.04, 0.12), 3),
                 ontime=round(rng.uniform(0.90, 0.98), 3),
                 mom=round(rng.uniform(-0.15, 0.30), 3),
                 new=rng.randint(2, 12), login=rng.randint(15, 30))
    orders = max(1, round(gmv / aov))
    refund_orders = round(orders * o['refund'])
    ship_orders = round(orders * rng.uniform(0.96, 0.99))
    ontime_orders = round(ship_orders * o['ontime'])
    gmv_prev = round(gmv / (1 + o['mom']), 2)
    metrics[mid] = dict(name=name, cat=cat, join=join, pts=pts, gmv=gmv,
                        orders=orders, refund_orders=refund_orders,
                        ship_orders=ship_orders, ontime_orders=ontime_orders,
                        new_items=o['new'], login_days=o['login'],
                        gmv_prev=gmv_prev, refund=o['refund'], ontime=o['ontime'],
                        mom=o['mom'], tier0=tier0)
    # 派生指标
    m = metrics[mid]
    m['aov_calc'] = round(gmv / orders, 2)
    m['refund_rate'] = round(refund_orders / orders, 4)
    m['ontime_rate'] = round(ontime_orders / ship_orders, 4)
    m['activity'] = round(o['login'] / 30, 4)
    m['mom'] = round((gmv - gmv_prev) / gmv_prev, 4)

# ============ 分层规则（MT-01~10） ============
def join_days(join):
    y, mo = join.split('-'); return (ASOF - date(int(y), int(mo), 1)).days

def tier_of(m):
    triggers = []
    # C红线（优先于一切）
    if m['pts'] >= 20: triggers.append('违规积分≥20')
    if m['refund_rate'] > 0.15: triggers.append('退款率>15%')
    if m['ontime_rate'] < 0.88: triggers.append('履约达标率<88%')
    if m['mom'] < -0.30: triggers.append('环比下滑>30%')
    if triggers:
        return 'C观察整改', '红线:' + '+'.join(triggers)
    # S头部
    if (m['gmv'] >= 300000 and m['refund_rate'] <= 0.08 and m['pts'] <= 10
            and m['ontime_rate'] >= 0.95):
        return 'S头部', 'GMV≥$300k+退款≤8%+积分≤10+履约≥95%'
    # A成长
    if (m['gmv'] >= 100000 and m['refund_rate'] <= 0.10 and m['pts'] <= 15
            and m['ontime_rate'] >= 0.92):
        return 'A成长', 'GMV≥$100k+退款≤10%+积分≤15+履约≥92%'
    # B培育
    new_store = join_days(m['join']) <= 180
    if new_store:
        return 'B培育', f'新店保护（入驻{join_days(m["join"])}天≤180天）'
    if m['gmv'] >= 30000 and m['refund_rate'] <= 0.12 and m['pts'] <= 20:
        return 'B培育', 'GMV≥$30k+退款≤12%+积分≤20'
    return 'C观察整改', '兜底：未达B培育条件'

prev_map = {'头部': 'S头部', '成长': 'A成长', '新店': 'B培育'}
for mid, m in metrics.items():
    t, why = tier_of(m)
    m['tier'] = t; m['why'] = why
    m['prev_tier'] = prev_map[m['tier0']]
    m['change'] = ('维持' if m['prev_tier'] == t else
                   ('上调' if ['S头部','A成长','B培育','C观察整改'].index(t) < ['S头部','A成长','B培育','C观察整改'].index(m['prev_tier']) else '下调'))
    jd = join_days(m['join'])
    print(f"{mid} {m['name'][:12]:14s} GMV{m['gmv']:>9,.0f} 退款{m['refund_rate']*100:5.1f}% 履约{m['ontime_rate']*100:5.1f}% "
          f"积分{m['pts']:>2d} 环比{m['mom']*100:+6.1f}% 入驻{jd:>3d}天 → {t:6s} ({why}) 上月{m['prev_tier']} {m['change']}")

summary = dict(tiers={t: sum(1 for m in metrics.values() if m['tier'] == t) for t in ['S头部','A成长','B培育','C观察整改']},
               total=len(metrics))
json.dump(dict(metrics=metrics, summary=summary), open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary, ensure_ascii=False))

# ============ 6. xlsx ============
import openpyxl

# ---------- 附件01 商家主数据与上月分层 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家主数据'
hdr = ['商家ID', '商家名称', '主营类目', '入驻月份', '入驻天数(至2025-11-01)', '上月分层(2025-10)',
       '当前违规积分', '近30天GMV(USD)', '近12月违规条数', '最近一次违规']
data = []
for mid, name, cat, tier0, join, pts, gmv, hist in MERCHANTS:
    m = metrics[mid]
    jd = join_days(m['join'])
    last_v = f"{hist[-1][0]} {VT_NAMES[hist[-1][1]]}({hist[-1][2]})" if hist else '无'
    data.append([mid, name, cat, join, jd, tier0, pts, gmv, len(hist), last_v])
style_sheet(ws, hdr, data, [9, 22, 12, 10, 20, 15, 12, 15, 13, 30],
            f'{PLATFORM} · 附件01 商家主数据与上月分层（复核基准日2025-11-01）',
            notes=['口径说明：①GMV=平台成交口径(USD)，全店近30天(2025-10-02~10-31)，不含运费与退款冲减；'
                   '②违规积分为2025-10-31快照值，按平台《商家违规积分管理规则》累计；'
                   '③上月分层(2025-10)为旧口径结果：头部/成长/新店，与本月S/A/B/C口径的沿革映射见附件04 MT-10备注；'
                   '④入驻天数=基准日−入驻月首日，自然日。'])
wb.save(os.path.join(ATT, '附件01_商家主数据与上月分层.xlsx'))

# ---------- 附件02 商家经营指标原始数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营指标原始数据'
hdr = ['商家ID', '商家名称', 'GMV_本30天(USD)', '订单数_本30天', '退款订单数_本30天',
       '发货订单数_本30天', '及时发货订单数_本30天', '上新商品数_本30天', '登录活跃天数_本30天', 'GMV_前30天(USD)']
data = []
for mid, name, cat, tier0, join, pts, gmv, hist in MERCHANTS:
    m = metrics[mid]
    data.append([mid, name, m['gmv'], m['orders'], m['refund_orders'], m['ship_orders'],
                 m['ontime_orders'], m['new_items'], m['login_days'], m['gmv_prev']])
style_sheet(ws, hdr, data, [9, 22, 15, 13, 15, 15, 17, 15, 16, 15],
            f'{PLATFORM} · 附件02 商家经营指标原始数据（2025-11月度复核）',
            notes=['口径说明：①统计窗=2025-10-02~2025-10-31(30天)，前30天=2025-09-02~10-01；'
                   '②订单数=支付成功订单数；退款订单数=统计窗内发起退款的订单数(含退货中)；'
                   '③发货订单数=需发货订单中实际发货数，及时发货=承诺时效内发货；'
                   '④登录活跃天数=商家主账号当月有登录记录的自然日数(上限30)；'
                   '⑤上新商品数=统计窗内新发布且审核通过的SKU数；GMV_前30天为同期口径。'])
wb.save(os.path.join(ATT, '附件02_商家经营指标原始数据.xlsx'))

# ---------- 附件03 经营指标口径与公式 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标公式'
hdr = ['指标名', '计算公式', '分子', '分母', '单位/精度', '用途', '备注']
rows = [
 ('客单价AOV', 'GMV_本30天 ÷ 订单数_本30天', 'GMV_本30天(USD)', '订单数_本30天', 'USD/单，保留2位小数', '参考指标', '不参与分层判定'),
 ('退款率', '退款订单数_本30天 ÷ 订单数_本30天', '退款订单数_本30天', '订单数_本30天', '%，保留1位小数', '分层判定(MT-03/06/07/09)', '按订单计不按金额；分母为订单数非发货数'),
 ('履约达标率', '及时发货订单数_本30天 ÷ 发货订单数_本30天', '及时发货订单数_本30天', '发货订单数_本30天', '%，保留1位小数', '分层判定(MT-04/06/07)', '分母为发货订单数；未发货超时单不计入分母'),
 ('运营活跃度', '登录活跃天数_本30天 ÷ 30', '登录活跃天数_本30天', '30(自然日)', '%，保留1位小数', '参考指标', '不参与分层判定'),
 ('GMV环比增长率', '(GMV_本30天 − GMV_前30天) ÷ GMV_前30天', 'GMV差额(USD)', 'GMV_前30天(USD)', '%，保留1位小数', '分层判定(MT-05)', '负值=下滑；分母为前30天GMV'),
 ('商品上新数', '上新商品数_本30天(直接取值)', '—', '—', '个', '参考指标', '不参与分层判定'),
]
style_sheet(ws, hdr, rows, [14, 40, 20, 18, 18, 22, 36],
            f'{PLATFORM} · 附件03 经营指标口径与计算公式',
            notes=['说明：①所有比率计算后按"保留1位小数"展示，判定时以未取整原值比对阈值(如退款率16.49%仍>15%)；'
                   '②分层判定只使用：GMV_本30天、退款率、履约达标率、GMV环比增长率、违规积分、入驻天数；'
                   '③AOV/活跃度/上新数为经营参考指标，不进入MT规则。'])
ws2 = wb.create_sheet('计算示例')
m2 = metrics['M-1002']
ex_rows = [
 ['M-1002 原始数据', 'GMV_本30天 / 订单数 / 退款订单数 / 发货订单数 / 及时发货订单数 / 登录天数 / GMV_前30天',
  f"{m2['gmv']:,.0f} / {m2['orders']:,} / {m2['refund_orders']:,} / {m2['ship_orders']:,} / {m2['ontime_orders']:,} / {m2['login_days']} / {m2['gmv_prev']:,.2f}"],
 ['客单价AOV', f"{m2['gmv']:,.0f} ÷ {m2['orders']:,}", f"{m2['aov_calc']} USD/单"],
 ['退款率', f"{m2['refund_orders']:,} ÷ {m2['orders']:,} × 100%", f"{m2['refund_rate']*100:.1f}%"],
 ['履约达标率', f"{m2['ontime_orders']:,} ÷ {m2['ship_orders']:,} × 100%", f"{m2['ontime_rate']*100:.1f}%"],
 ['运营活跃度', f"{m2['login_days']} ÷ 30 × 100%", f"{m2['activity']*100:.1f}%"],
 ['GMV环比增长率', f"({m2['gmv']:,.0f} − {m2['gmv_prev']:,.2f}) ÷ {m2['gmv_prev']:,.2f} × 100%", f"{m2['mom']*100:+.1f}%"],
]
style_sheet(ws2, ['示例项', '取值/计算过程', '结果/说明'], ex_rows, [16, 52, 22],
            f'{PLATFORM} · 附件03 计算示例（以M-1002为例）', notes=None)
wb.save(os.path.join(ATT, '附件03_经营指标口径与公式.xlsx'))
print('xlsx part1 done')

# ---------- 附件04 商家分层规则 MT-01~10 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分层规则'
hdr = ['规则编号', '判定顺序', '规则名称', '判定条件', '结果层级', '说明']
rows = [
 ('MT-01', '第1步', '评估顺序', '按MT-02→MT-10顺序逐条判定，先命中先定级；红线(MT-02~05)优先于一切正向层级与新店保护', '—', '判定总纲'),
 ('MT-02', '第2步', 'C红线-违规积分', '当前违规积分 ≥ 20分', 'C观察整改', '任一红线触发即C，不再向下判定'),
 ('MT-03', '第3步', 'C红线-退款率', '退款率 > 15%', 'C观察整改', '按订单计；严格大于，=15.0%不触发'),
 ('MT-04', '第4步', 'C红线-履约达标率', '履约达标率 < 88%', 'C观察整改', '严格小于，=88.0%不触发'),
 ('MT-05', '第5步', 'C红线-GMV环比下滑', 'GMV环比增长率 < −30%', 'C观察整改', '严格小于−30%，=−30.0%不触发'),
 ('MT-06', '第6步', 'S头部', 'GMV_本30天 ≥ $300,000 且 退款率 ≤ 8% 且 违规积分 ≤ 10 且 履约达标率 ≥ 95%', 'S头部', '四项条件须同时满足'),
 ('MT-07', '第7步', 'A成长', 'GMV_本30天 ≥ $100,000 且 退款率 ≤ 10% 且 违规积分 ≤ 15 且 履约达标率 ≥ 92%', 'A成长', '不满足S但满足A→A；红线已在MT-02~05排除'),
 ('MT-08', '第8步', 'B培育-新店保护', '入驻天数 ≤ 180天（基准日2025-11-01，按入驻月首日起算自然日）', 'B培育', '仅限未触发MT-02~05红线的新店'),
 ('MT-09', '第9步', 'B培育-规模达标', 'GMV_本30天 ≥ $30,000 且 退款率 ≤ 12% 且 违规积分 ≤ 20', 'B培育', '非新店且未触红线、未达A/S的达标商家'),
 ('MT-10', '第10步', 'C观察整改-兜底', '未触发MT-02~05红线，且不满足MT-06~09任一条件', 'C观察整改', '含低GMV老店、指标不达标商家'),
]
style_sheet(ws, hdr, rows, [9, 9, 20, 62, 12, 34],
            f'{PLATFORM} · 附件04 商家分层规则（MT-01~MT-10，唯一判定依据）',
            notes=['边界口径：①"≥/≤"含本数，">/<"不含本数；②红线(MT-02~05)任一触发即判C，优先于S/A/B与新店保护(MT-08)；'
                   '③比率判定用未取整原值；④层级沿革：上月"头部"≈本月S头部、"成长"≈A成长、"新店"≈B培育，上月无C级，'
                   '本月C观察整改为新增层级(整改/观察名单)；⑤入驻天数=2025-11-01−入驻月首日。'])
wb.save(os.path.join(ATT, '附件04_商家分层规则MT-01~10.xlsx'))

# ---------- 附件05 分层权益与经营要求 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分层权益'
hdr = ['层级', '佣金率', '搜索流量加权', '大促活动坑位', '结算周期', '专属支持', '月度经营要求']
rows = [
 ('S头部', '3.5%', '+20%', '首页活动优先', 'T+7', '专属运营+季度战略复盘', 'GMV环比不下滑>10%；违规积分≤10；履约≥95%'),
 ('A成长', '5.0%', '+10%', '品类坑位优先', 'T+10', '月度运营陪跑', 'GMV环比不下滑>15%；违规积分≤15；履约≥92%；退款率≤10%'),
 ('B培育', '6.0%', '基础', '普通坑位', 'T+15', '新店90天流量扶持+月度陪跑', '新店期GMV≥$8,000/月；违规积分≤20；履约≥88%'),
 ('C观察整改', '8.0%(上浮)', '限制', '暂停报名', 'T+30(保证金冻结50%)', '整改督导', '30天整改期：退款率≤12%、履约≥90%、积分清零或≤10；达标恢复B'),
]
style_sheet(ws, hdr, rows, [12, 12, 14, 16, 16, 26, 52],
            f'{PLATFORM} · 附件05 分层权益与经营要求',
            notes=['说明：①权益自本月分层结果生效次月起执行；②C观察整改商家进入30天整改期，期满复核达标恢复B培育、'
                   '未达标延长整改或启动清退评估；③经营要求为下月考核口径，不影响本月分层判定。'])
wb.save(os.path.join(ATT, '附件05_分层权益与经营要求.xlsx'))
print('xlsx part2 done')

# ---------- 交付物 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '指标明细'
hdr = ['商家ID', '商家名称', '主营类目', 'GMV_本30天(USD)', '订单数', '退款订单数',
       '退款率%', '发货订单数', '及时发货订单数', '履约达标率%', '登录活跃天数',
       '运营活跃度%', 'GMV_前30天(USD)', 'GMV环比增长率%', '上新商品数', '客单价AOV(USD)']
data = []
order_ids = [m[0] for m in MERCHANTS]
for mid in order_ids:
    m = metrics[mid]
    data.append([mid, m['name'], m['cat'], m['gmv'], m['orders'], m['refund_orders'],
                 round(m['refund_rate']*100, 1), m['ship_orders'], m['ontime_orders'],
                 round(m['ontime_rate']*100, 1), m['login_days'], round(m['activity']*100, 1),
                 m['gmv_prev'], round(m['mom']*100, 1), m['new_items'], m['aov_calc']])
style_sheet(ws, hdr, data, [9, 20, 11, 14, 10, 11, 9, 11, 13, 12, 11, 11, 14, 15, 10, 13],
            f'{PLATFORM} · 商家经营指标与分层结果表 · Sheet1 经营指标明细（28家，2025-11月度）',
            notes=['口径：指标公式见附件03；退款率=退款订单数÷订单数；履约达标率=及时发货÷发货订单数；'
                   'GMV环比=(本30天−前30天)÷前30天；展示值保留1位小数，判定用未取整原值。'])

ws2 = wb.create_sheet('分层结果')
hdr2 = ['商家ID', '商家名称', '主营类目', '上月分层', '本月分层', '变动', '判定依据(MT规则)', '触发红线']
data2 = []
for mid in order_ids:
    m = metrics[mid]
    red = '' if not m['why'].startswith('红线') else m['why'].replace('红线:', '')
    data2.append([mid, m['name'], m['cat'], m['prev_tier'], m['tier'], m['change'], m['why'], red])
style_sheet(ws2, hdr2, data2, [9, 20, 11, 10, 11, 7, 52, 30],
            f'{PLATFORM} · 商家经营指标与分层结果表 · Sheet2 分层结果（MT-01~10判定）',
            notes=['口径：判定顺序MT-02红线→MT-06 S→MT-07 A→MT-08/09 B→MT-10 C兜底；'
                   '红线=违规积分≥20/退款率>15%/履约<88%/环比<-30%，任一触发即C且优先于新店保护。'])

ws3 = wb.create_sheet('分层汇总与异常')
tiers = ['S头部', 'A成长', 'B培育', 'C观察整改']
tier_rows = []
for t in tiers:
    ms = [metrics[i] for i in order_ids if metrics[i]['tier'] == t]
    gmv_sum = sum(m['gmv'] for m in ms)
    tier_rows.append([t, len(ms), f"{len(ms)/28*100:.1f}%", f"{gmv_sum:,.0f}",
                      f"{gmv_sum/sum(m['gmv'] for m in metrics.values())*100:.1f}%"])
hdr3 = ['层级', '商家数', '占比(分母=28家)', '层级GMV合计(USD)', '层级GMV占比(分母=全平台GMV)']
style_sheet(ws3, hdr3, tier_rows, [12, 10, 18, 20, 26],
            f'{PLATFORM} · 分层汇总（2025-11月度复核）', notes=None)
ws3.append([])
ch = {}
for mid in order_ids:
    c = metrics[mid]['change']; ch[c] = ch.get(c, 0) + 1
ws3.append(['变动统计', '下调', '维持', '上调', '合计'])
ws3.append(['商家数', ch.get('下调', 0), ch.get('维持', 0), ch.get('上调', 0), len(order_ids)])
ws3.append([])
ws3.append(['C观察整改商家整改清单（30天整改期，口径见附件05）'])
c_rows = [[mid, metrics[mid]['name'], metrics[mid]['why']] for mid in order_ids if metrics[mid]['tier'] == 'C观察整改']
for r in c_rows: ws3.append(r)
wb.save(os.path.join(DEL, '商家经营指标与分层结果表.xlsx'))
print('DELIVERABLE DONE')
print('tier GMV sums:', {t: sum(metrics[i]['gmv'] for i in order_ids if metrics[i]['tier']==t) for t in tiers})
print('total GMV:', sum(m['gmv'] for m in metrics.values()), 'changes:', ch)
