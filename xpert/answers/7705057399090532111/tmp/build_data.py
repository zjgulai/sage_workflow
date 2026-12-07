#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057399090532111 · 店铺经营计划工作流/制定店铺活动日历
场景：棉朵BloomBaby品牌营销中心大促运营经理，2025-11-01双11启动日。
制定2025-11-01~2026-01-31全渠道大促活动日历：平台大促必排+品牌自营候选筛选，
含冲突校验、折扣合规、预算效率筛选与GMV/预算测算。

生成 attachments(4份xlsx) + deliverables/ + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp'))
from wave33_common import style_sheet, save_wb, usd
import wave_68_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = '棉朵BloomBaby'
ASOF = '2025-11-01'
WIN_START, WIN_END = date(2025, 11, 1), date(2026, 1, 31)
BUDGET_CAP = 60_000.0          # 全日历活动预算上限 USD（含平台大促）
MIN_GAP = 5                    # 同店铺相邻活动间隔下限（自然日，结束日→开始日）

# ============ 附件03 基线GMV（推导后写入附件，权威值）============
# 基线=无促销情形预测：2025-10实际 × 渠道月度系数，取整到百位
BASE_FACTOR = {'Amazon': {'2025-11': 1.05, '2025-12': 1.08, '2026-01': 0.92},
               'TikTok': {'2025-11': 1.08, '2025-12': 1.15, '2026-01': 0.95},
               'DTC':    {'2025-11': 1.02, '2025-12': 1.05, '2026-01': 0.90},
               'ML':     {'2025-11': 1.15, '2025-12': 1.10, '2026-01': 1.05}}
BASE_MONTHS = ['2025-11', '2025-12', '2026-01']
BASE_GMV = {}
for c, n, ch, ccy, lv, la, note in W.STORES:
    oct_gmv = W.store_gmv(c, '2025-10')
    BASE_GMV[c] = {m: round(oct_gmv * BASE_FACTOR[ch][m] / 100) * 100 for m in BASE_MONTHS}
DIM = {'2025-11': 30, '2025-12': 31, '2026-01': 31}

def window_base(store, d1, d2):
    """店铺在日期窗内的基线GMV = Σ每日(当月基线÷当月天数)"""
    tot = 0.0
    cur = d1
    while cur <= d2:
        m = f'{cur.year}-{cur.month:02d}'
        tot += BASE_GMV[store][m] / DIM[m]
        cur += timedelta(days=1)
    return tot

# ============ 附件01 平台活动日历（必排）============
# (id, 名称, 平台, 适用店铺tuple, 起, 止, uplift, 预算费率)
PLAT = [
 ('PE-01', 'Amazon黑五网一', 'Amazon', ('ST-AMZ-US', 'ST-AMZ-DE', 'ST-AMZ-UK'),
  date(2025, 11, 28), date(2025, 12, 2), 0.35, 0.045),
 ('PE-02', 'Amazon Holiday Deals', 'Amazon', ('ST-AMZ-US', 'ST-AMZ-DE', 'ST-AMZ-UK'),
  date(2025, 12, 15), date(2025, 12, 25), 0.22, 0.035),
 ('PE-03', 'TikTok 12.12大促', 'TikTok', ('ST-TT-US', 'ST-TT-UK'),
  date(2025, 12, 12), date(2025, 12, 14), 0.30, 0.040),
 ('PE-04', 'TikTok新春年货节', 'TikTok', ('ST-TT-US', 'ST-TT-UK'),
  date(2026, 1, 15), date(2026, 1, 25), 0.25, 0.038),
 ('PE-05', 'Shopify BFCM独立站狂欢', 'Shopify', ('ST-SHOP',),
  date(2025, 11, 28), date(2025, 12, 2), 0.35, 0.042),
 ('PE-06', 'Shopify圣诞礼品季', 'Shopify', ('ST-SHOP',),
  date(2025, 12, 15), date(2025, 12, 25), 0.22, 0.032),
 ('PE-07', 'Mercado Libre El Buen Fin', 'MercadoLibre', ('ST-ML-MX',),
  date(2025, 11, 14), date(2025, 11, 16), 0.30, 0.030),
 ('PE-08', 'Mercado Libre圣诞季Nochebuena', 'MercadoLibre', ('ST-ML-MX',),
  date(2025, 12, 18), date(2025, 12, 24), 0.25, 0.030),
]

# ============ 附件02 品牌自营活动候选库 ============
# (id, 名称, 类型, 适用店铺tuple, 起, 止, 折扣档, 折扣上限%, uplift, 预算费率, 优先级)
ALL7 = tuple(s[0] for s in W.STORES)
AMZ3 = ('ST-AMZ-US', 'ST-AMZ-DE', 'ST-AMZ-UK')
CAND = [
 ('BR-01', '棉朵会员日', '品牌自营', ALL7,
  date(2025, 11, 8), date(2025, 11, 10), '中促', 0.25, 0.18, 0.035, 1),
 ('BR-02', '纸尿裤囤货节', '品类主题', AMZ3 + ('ST-SHOP',),
  date(2025, 11, 19), date(2025, 11, 21), '中促', 0.25, 0.15, 0.032, 2),
 ('BR-03', '新品首发·辅食机FM-02', '新品首发', ('ST-AMZ-US', 'ST-SHOP', 'ST-TT-US'),
  date(2025, 12, 8), date(2025, 12, 10), '浅促', 0.15, 0.12, 0.030, 4),
 ('BR-04', '圣诞送礼季自营', '品牌自营', ('ST-TT-US', 'ST-TT-UK', 'ST-ML-MX'),
  date(2025, 12, 27), date(2025, 12, 29), '中促', 0.25, 0.14, 0.030, 5),
 ('BR-05', '满赠买赠活动', '买赠', ('ST-SHOP',),
  date(2025, 12, 8), date(2025, 12, 10), '买赠', 0.00, 0.08, 0.025, 6),
 ('BR-06', '年货节·母婴好物', '品牌自营', AMZ3 + ('ST-SHOP', 'ST-ML-MX'),
  date(2026, 1, 10), date(2026, 1, 20), '中促', 0.25, 0.16, 0.033, 2),
 ('BR-07', '达人专场直播', '达人营销', ('ST-TT-US', 'ST-TT-UK'),
  date(2025, 12, 19), date(2025, 12, 21), '浅促', 0.15, 0.20, 0.040, 3),
 ('BR-08', '家居清仓特卖', '清仓', AMZ3[:2] + ('ST-SHOP',),
  date(2025, 12, 26), date(2025, 12, 30), '深促', 0.40, 0.25, 0.028, 7),
 ('BR-09', '双旦跨年夜场', '品牌自营', ('ST-SHOP', 'ST-TT-US'),
  date(2026, 1, 3), date(2026, 1, 5), '浅促', 0.15, 0.10, 0.028, 5),
]
DISCOUNT_CAP = {'浅促': 0.15, '中促': 0.25, '深促': 0.40, '买赠': 0.00}

def act_days(d1, d2):
    return (d2 - d1).days + 1

def act_base(scope, d1, d2):
    """有效店铺在日期窗内的基线窗口GMV合计"""
    return sum(window_base(s, d1, d2) for s in scope)

def act_metrics(base, uplift, rate):
    expected = base * (1 + uplift)
    budget = expected * rate
    incr = base * uplift
    eff = incr / budget if budget else 0
    return dict(base=base, expected=expected, budget=budget, incr=incr, eff=eff)

# ============ 筛选流水线 ============
# 统一活动记录：dict(id, kind, stores=有效店铺, d1, d2)；平台大促先全部入簿
booked = [dict(id=p[0], kind='平台大促', stores=list(p[3]), d1=p[4], d2=p[5]) for p in PLAT]
plat_budget = sum(act_metrics(act_base(p[3], p[4], p[5]), p[6], p[7])['budget'] for p in PLAT)

def store_conflict(s, d1, d2):
    """店铺 s 在 [d1,d2] 是否与已入簿活动冲突；返回冲突活动id或None"""
    for b in booked:
        if s not in b['stores']:
            continue
        ad1, ad2 = b['d1'], b['d2']
        if d1 <= ad2 and ad1 <= d2:                      # 日期窗重叠
            return b['id']
        gap = (d1 - ad2).days if d1 > ad2 else (ad1 - d2).days
        if 0 <= gap < MIN_GAP:                            # 间隔不足
            return b['id']
    return None

# Step2 自营候选：①折扣合规→②冲突解决(按优先级)→③预算效率
cand_sorted = sorted(CAND, key=lambda c: c[10])
survivors = []         # (cand, eff_stores, dropped[(store,conflict_id)])
rejected = []          # (id, 原因, 详情)
for c in cand_sorted:
    cid, name, typ, scope, d1, d2, tier, cap, up, rate, pri = c
    # ① 折扣合规：自营活动折扣档≤中促（深促仅限平台大促）
    if tier == '深促':
        rejected.append((cid, '折扣违规', f'自营活动折扣档「深促」上限{cap:.0%}，规则限定自营≤中促25%，仅平台大促可用深促'))
        continue
    # ② 冲突解决：逐店铺检查，与平台大促+已接受自营
    eff, dropped = [], []
    for s in scope:
        conf = store_conflict(s, d1, d2)
        (dropped.append((s, conf)) if conf else eff.append(s))
    if not eff:
        rejected.append((cid, '全部店铺冲突', f'适用店铺{len(scope)}个均与已排活动冲突或间隔<{MIN_GAP}天'))
        continue
    survivors.append((c, eff, dropped))
    booked.append(dict(id=cid, kind='自营候选', stores=list(eff), d1=d1, d2=d2))

# ③ 预算效率筛选
survivors_metrics = []
for c, eff, dropped in survivors:
    m = act_metrics(act_base(eff, c[4], c[5]), c[8], c[9])
    survivors_metrics.append((c, eff, dropped, m))
survivors_metrics.sort(key=lambda x: -x[3]['eff'])

remaining = BUDGET_CAP - plat_budget
selected_self = []
for c, eff, dropped, m in survivors_metrics:
    if m['budget'] <= remaining + 1e-9:
        selected_self.append((c, eff, dropped, m))
        remaining -= m['budget']
    else:
        rejected.append((c[0], '预算不足',
                         f'效率{m["eff"]:.2f}测算预算USD {m["budget"]:,.0f}超出剩余额度USD {remaining:,.0f}（总额上限USD {BUDGET_CAP:,.0f}）'))

# ============ 汇总 ============
calendar = []   # 平台大促行
for p in PLAT:
    for s in p[3]:
        b = window_base(s, p[4], p[5])
        m = act_metrics(b, p[6], p[7])
        calendar.append(dict(kind='平台大促', id=p[0], name=p[1], store=s,
                             d1=p[4], d2=p[5], days=act_days(p[4], p[5]),
                             uplift=p[6], rate=p[7], base=round(b, 2),
                             expected=round(m['expected'], 2), budget=round(m['budget'], 2)))
for c, eff, dropped, m in selected_self:
    for s in eff:
        b = window_base(s, c[4], c[5])
        mm = act_metrics(b, c[8], c[9])
        calendar.append(dict(kind='品牌自营', id=c[0], name=c[1], store=s,
                             d1=c[4], d2=c[5], days=act_days(c[4], c[5]),
                             uplift=c[8], rate=c[9], base=round(b, 2),
                             expected=round(mm['expected'], 2), budget=round(mm['budget'], 2)))
calendar.sort(key=lambda r: (r['d1'], r['id'], r['store']))

tot_base = sum(r['base'] for r in calendar)
tot_expected = sum(r['expected'] for r in calendar)
tot_budget = sum(r['budget'] for r in calendar)
tot_incr = tot_expected - tot_base
plat_rows = [r for r in calendar if r['kind'] == '平台大促']
self_rows = [r for r in calendar if r['kind'] == '品牌自营']

DERIVED = dict(
    base_gmv=BASE_GMV, base_factor=BASE_FACTOR,
    plat=[dict(id=p[0], name=p[1], stores=list(p[3]), d1=str(p[4]), d2=str(p[5]),
               days=act_days(p[4], p[5]), uplift=p[6], rate=p[7],
               base=round(act_base(p[3], p[4], p[5]), 2),
               **{k: round(v, 2) for k, v in act_metrics(act_base(p[3], p[4], p[5]), p[6], p[7]).items() if k != 'base'})
          for p in PLAT],
    cand=[dict(id=c[0], name=c[1], typ=c[2], scope=list(c[3]), d1=str(c[4]), d2=str(c[5]),
               days=act_days(c[4], c[5]), tier=c[6], cap=c[7], uplift=c[8], rate=c[9], pri=c[10])
          for c in CAND],
    survivors=[dict(id=c[0], eff_stores=eff, dropped=[list(x) for x in dropped],
                     budget=round(m['budget'], 2), eff=round(m['eff'], 4),
                     base=round(m['base'], 2), expected=round(m['expected'], 2),
                     incr=round(m['incr'], 2)) for c, eff, dropped, m in survivors_metrics],
    selected=[x[0][0] for x in selected_self],
    rejected=[dict(id=r[0], reason=r[1], detail=r[2]) for r in rejected],
    calendar=calendar, tot_base=round(tot_base, 2), tot_expected=round(tot_expected, 2),
    tot_budget=round(tot_budget, 2), tot_incr=round(tot_incr, 2),
    plat_budget=round(plat_budget, 2), budget_cap=BUDGET_CAP, min_gap=MIN_GAP,
    plat_rows=len(plat_rows), self_rows=len(self_rows),
)
json.dump(DERIVED, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 平台活动日历 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '平台活动日历'
rows = [[p[0], p[1], p[2], '、'.join(W.STORE[s][1] for s in p[3]),
         f'{p[4]}~{p[5]}', act_days(p[4], p[5]), f'{p[6]:.0%}', f'{p[7]:.1%}', '必排'] for p in PLAT]
style_sheet(ws, ['活动编号', '活动名称', '平台', '适用店铺', '日期窗', '天数', '预期GMV uplift', '预算费率', '执行标记'],
            rows, [10, 26, 12, 40, 24, 8, 14, 12, 10],
            f'{BRAND} · 平台大促活动日历（2025-11~2026-01，基准日{ASOF}）',
            notes=['平台大促日期窗为平台官方口径，不可改期；全部必排，预算计入总盘子。',
                   '预期GMV=基线窗口GMV×(1+uplift)；活动预算=预期GMV×预算费率。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件01_平台活动日历.xlsx'))

# ============ 附件02 自营活动候选库 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '自营候选库'
rows = [[c[0], c[1], c[2], '、'.join(W.STORE[s][1] for s in c[3]),
         f'{c[4]}~{c[5]}', act_days(c[4], c[5]), c[6], f'{c[7]:.0%}',
         f'{c[8]:.0%}', f'{c[9]:.1%}', c[10]] for c in CAND]
style_sheet(ws, ['候选编号', '活动名称', '类型', '适用店铺', '建议日期窗', '天数',
                 '折扣档', '折扣上限', '预期GMV uplift', '预算费率', '优先级'],
            rows, [10, 22, 10, 44, 24, 8, 10, 10, 14, 12, 8],
            f'{BRAND} · 品牌自营活动候选库（9个候选，基准日{ASOF}）',
            notes=['折扣档：浅促≤15%、中促≤25%、深促≤40%（仅限平台大促）、买赠=不打折以赠品替代。',
                   '优先级数字越小越优先；自营活动折扣档不得超过中促（规则见附件04 R-03）。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件02_品牌自营活动候选库.xlsx'))

# ============ 附件03 店铺月度基线GMV ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度基线GMV'
rows = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    rows.append([c, n, ch] + [BASE_GMV[c][m] for m in BASE_MONTHS]
                + [round(sum(BASE_GMV[c].values()), 2)])
style_sheet(ws, ['店铺编码', '店铺名称', '渠道类型'] + BASE_MONTHS + ['三月合计(USD)'],
            rows, [13, 20, 10, 14, 14, 14, 16],
            f'{BRAND} · 店铺月度基线GMV（无促销情形预测，USD，基准日{ASOF}）',
            notes=['基线=2025-10实际GMV×渠道月度系数（Amazon 1.05/1.08/0.92、TikTok 1.08/1.15/0.95、DTC 1.02/1.05/0.90、ML 1.15/1.10/1.05），取整到百位。',
                   '窗口基线GMV=Σ窗口内每日(当月基线÷当月天数)；跨月窗口按日拆分。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件03_店铺月度基线GMV.xlsx'))

# ============ 附件04 活动排期与预算规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '排期预算规则'
rules = [
 ('R-01', '日历范围与必排项',
  f'日历周期=2025-11-01~2026-01-31；附件01平台大促8场全部必排且日期不可改，其预算计入总预算。'),
 ('R-02', '冲突与间隔规则',
  f'同一店铺任意两场活动日期窗不得重叠；相邻活动间隔=下一场开始日−上一场结束日（自然日）≥{MIN_GAP}天。自营活动与平台大促冲突时，仅剔除冲突店铺、其余店铺照常执行；若全部店铺冲突则该候选取消。自营活动之间按优先级（数字小者优先）依次解决冲突，被剔除店铺不再回补。'),
 ('R-03', '折扣合规',
  '折扣档上限：浅促≤15%、中促≤25%、买赠不打折；深促≤40%仅限平台大促，自营活动出现深促档直接取消（不进入后续筛选）。'),
 ('R-04', 'GMV与预算测算',
  '窗口基线GMV=Σ店铺Σ窗口内每日(当月基线÷当月天数)；预期活动GMV=基线窗口GMV×(1+uplift)；活动预算=预期GMV×预算费率；GMV增量=基线×uplift；效率=GMV增量÷预算。'),
 ('R-05', '预算总额与效率筛选',
  f'全日历活动预算合计≤USD {BUDGET_CAP:,.0f}（平台大促优先保障）。自营候选在冲突解决后按效率降序贪心入选：单个候选预算≤剩余额度则入选，否则跳过继续尝试下一候选；筛选顺序为①折扣合规→②冲突解决→③预算效率，前序淘汰不再复活。'),
 ('R-06', '口径与输出',
  '金额统一USD；百分比保留1位小数并标注分母；交付物须含活动排期总表（活动×店铺行）、预算与GMV测算表（全部候选含未入选）、取舍与冲突说明三表；所有数字可由附件01~03独立复算。'),
]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'],
            [[a, b, c] for a, b, c in rules], [10, 20, 110],
            f'{BRAND} · 店铺活动日历排期与预算规则（R-01~R-06，基准日{ASOF}）',
            notes=['本附件为排期与预算口径唯一依据；冲突判定与预算筛选顺序不可颠倒。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_活动排期与预算规则.xlsx'))

# ============ 交付物 ============
wb = openpyxl.Workbook()
# S1 活动排期总表
ws = wb.active; ws.title = '活动排期总表'
rows = [[r['id'], r['name'], r['kind'], W.STORE[r['store']][1],
         f"{r['d1']}~{r['d2']}", r['days'], f"{r['uplift']:.0%}", f"{r['rate']:.1%}",
         round(r['base']), round(r['expected']), round(r['budget'])] for r in calendar]
style_sheet(ws, ['活动编号', '活动名称', '类型', '店铺', '日期窗', '天数',
                 '预期GMV uplift', '预算费率', '基线窗口GMV(USD)', '预期活动GMV(USD)', '活动预算(USD)'],
            rows, [10, 24, 10, 20, 24, 8, 14, 12, 18, 20, 16],
            f'{BRAND} · 2025-11~2026-01大促活动日历——活动×店铺排期（共{len(rows)}行）',
            notes=['平台大促8场×适用店铺+入选自营活动×有效店铺；未入选候选见「取舍说明」表。',
                   '基线窗口GMV=Σ每日当月基线÷当月天数；预期GMV=基线×(1+uplift)；预算=预期GMV×费率。'],
            freeze=5)
# S2 预算与GMV测算（全部候选）
ws2 = wb.create_sheet('预算GMV测算')
rows2 = []
for p in DERIVED['plat']:
    rows2.append([p['id'], p['name'], '平台大促', '、'.join(W.STORE[s][1] for s in p['stores']),
                  f"{p['d1']}~{p['d2']}", p['days'], f"{p['uplift']:.0%}", f"{p['rate']:.1%}",
                  round(p['base']), round(p['expected']), round(p['budget']), '入选(必排)', '—'])
for sv in DERIVED['survivors']:
    c = next(x for x in DERIVED['cand'] if x['id'] == sv['id'])
    status = '入选' if sv['id'] in DERIVED['selected'] else '未入选'
    reason = next((r['reason'] for r in DERIVED['rejected'] if r['id'] == sv['id']), '—')
    rows2.append([sv['id'], c['name'], '品牌自营', '、'.join(W.STORE[s][1] for s in sv['eff_stores']),
                  f"{c['d1']}~{c['d2']}", c['days'], f"{c['uplift']:.0%}", f"{c['rate']:.1%}",
                  round(sv['base']), round(sv['expected']), round(sv['budget']),
                  status, f"剔除店铺:{'、'.join(d[0] for d in sv['dropped']) or '无'}；{reason}"])
for r in DERIVED['rejected']:
    if r['id'] in [s['id'] for s in DERIVED['survivors']]:
        continue
    c = next(x for x in DERIVED['cand'] if x['id'] == r['id'])
    rows2.append([r['id'], c['name'], '品牌自营', '、'.join(W.STORE[s][1] for s in c['scope']),
                  f"{c['d1']}~{c['d2']}", c['days'], f"{c['uplift']:.0%}", f"{c['rate']:.1%}",
                  '—', '—', '—', '未入选', r['reason']])
rows2.append(['合计', '—', '—', '—', '—', '—', '—', '—',
              round(tot_base, 2), round(tot_expected, 2), round(tot_budget, 2), '—', '—'])
style_sheet(ws2, ['活动编号', '活动名称', '类型', '有效店铺', '日期窗', '天数',
                  'uplift', '预算费率', '基线窗口GMV(USD)', '预期活动GMV(USD)',
                  '活动预算(USD)', '入选状态', '备注'],
            rows2, [10, 22, 10, 40, 24, 8, 9, 10, 18, 18, 16, 10, 40],
            '全部活动候选预算与GMV测算（含未入选，合计行为入选口径）',
            notes=[f'预算总额上限USD {BUDGET_CAP:,.0f}；入选活动预算合计USD {tot_budget:,.2f}；平台大促预算USD {DERIVED["plat_budget"]:,.2f}。',
                   '效率=GMV增量÷预算；未入选候选不参与合计行。'],
            freeze=5)
# S3 取舍与冲突说明
ws3 = wb.create_sheet('取舍与冲突说明')
rej_rows = [[r['id'], next(c['name'] for c in DERIVED['cand'] if c['id'] == r['id']),
             r['reason'], r['detail']] for r in DERIVED['rejected']]
conf_rows = []
for sv in DERIVED['survivors']:
    for d in sv['dropped']:
        conf_rows.append([sv['id'], W.STORE[d[0]][1], f'与{d[1]}冲突', '冲突剔除该店铺，其余店铺照常执行'])
style_sheet(ws3, ['对象', '说明', '判定', '明细'],
            [['入选自营活动', '、'.join(DERIVED['selected']), '预算效率入选',
              f"效率排序后贪心入选，合计预算USD {sum(s['budget'] for s in DERIVED['survivors'] if s['id'] in DERIVED['selected']):,.0f}"]] +
            [[f"未入选-{r[0]}", r[1], r[2], r[3]] for r in rej_rows] +
            conf_rows,
            [18, 30, 14, 80],
            '活动取舍与冲突说明', freeze=4)
# S4 口径
ws4 = wb.create_sheet('口径说明')
style_sheet(ws4, ['项目', '口径'],
            [['金额口径', '全部金额USD；当地货币不在本任务范围'],
             ['基线GMV', '附件03月度基线（2025-10实际×渠道系数）；窗口基线=Σ每日当月基线÷当月天数'],
             ['预期GMV', '基线窗口GMV×(1+uplift)；uplift为该活动类型权威参数'],
             ['预算', '预期GMV×预算费率；总额≤USD 60,000（平台大促优先）'],
             ['冲突规则', f"同店铺日期窗不重叠且间隔≥{MIN_GAP}天；自营冲突剔除店铺级执行"],
             ['筛选顺序', '①折扣合规→②冲突解决→③预算效率；前序淘汰不复活'],
             ['合计', f"入选活动{len(rows)}行（平台{DERIVED['plat_rows']}+自营{DERIVED['self_rows']}）；基线窗口GMV USD {tot_base:,.2f}；预期GMV USD {tot_expected:,.2f}；增量GMV USD {tot_incr:,.2f}；预算 USD {tot_budget:,.2f}"]],
            [16, 110], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '2025-11至2026-01大促活动日历.xlsx'))

print('base_gmv:', {k: v for k, v in BASE_GMV.items()})
print('plat_budget', round(plat_budget, 2))
print('selected', DERIVED['selected'])
print('rejected', [(r['id'], r['reason']) for r in DERIVED['rejected']])
print('tot_base %.2f expected %.2f budget %.2f incr %.2f' % (tot_base, tot_expected, tot_budget, tot_incr))
print('rows', len(rows), 'plat_rows', DERIVED['plat_rows'], 'self_rows', DERIVED['self_rows'])
for sv in DERIVED['survivors']:
    print(sv['id'], sv['eff_stores'], 'budget', sv['budget'], 'eff', sv['eff'], 'dropped', sv['dropped'])
