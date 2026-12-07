#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby WMS-ERP库存同步故障影响分析任务数据生成器
任务：7705057320996294440 技术服务与事件响应工作流 > 分析技术事件影响
基准日：2025-11-01；同步故障：2025-10-30 02:00失败，10-31 18:00发现，11-01 06:00修复
影响期：2025-10-30~10-31（2天）；范围：海外履约三仓（FBA美西/FBA欧洲/墨西哥海外仓）
生成：
  attachments/附件01_库存同步事件说明与SKU清单.xlsx（21个SKU）
  attachments/附件02_分仓库存对照表.xlsx（SKU×仓：系统可售/实盘可售/周均日销量/零售价）
  attachments/附件03_事件窗口订单流水.xlsx（SKU×仓×日 10-28~10-31）
  attachments/附件04_影响核算规则.xlsx（IS-01~IS-07）
  attachments/附件05_渠道履约映射与绩效口径.xlsx
  deliverables/库存同步故障业务影响分析报告.xlsx
  tmp/derived.json
口径（附件04权威）：
  超卖敞口=Σ仓max(0,系统可售-实盘可售)；阻断=Σ系统可售=0且Σ实盘>0；低估=Σ系统<Σ实盘且Σ系统>0
  被迫取消订单=min(超卖敞口合计, 窗口订单件数合计)（1订单=1件，保守估计）
  阻断损失订单=min(Σ实盘可售, 周均日销量×影响期天数)
  金额=取消订单×零售价+阻断损失×零售价+取消订单×2.5处理成本
"""
import json, sys, random
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave89_common as C
import wave36_common as W36
from wave36_common import style_sheet

ROOT = Path('/Users/pray/project/xpert/answers/7705057320996294440')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
random.seed(89003)

WH3 = ['FBA美西', 'FBA欧洲', '墨西哥海外仓']
SHARE3 = {'FBA美西':0.45, 'FBA欧洲':0.35, '墨西哥海外仓':0.20}
SHARE2 = {'FBA美西':0.55, 'FBA欧洲':0.45}
DAYS = ['2025-10-28', '2025-10-29', '2025-10-30', '2025-10-31']
DAY_F = {'2025-10-28':0.92, '2025-10-29':1.00, '2025-10-30':1.08, '2025-10-31':1.15}
WINDOW_DAYS = ['2025-10-30', '2025-10-31']
IMPACT_DAYS = 2
CANCEL_FEE = 2.5

# SKU主数据：(code, whs, {wh:(sys,phy)}, 周均日销量)
# archetype由数据推导；阻断型 sys=0
SKU_STOCK = {
 # ---- 超卖型（系统>实盘）----
 'NB-DB01': (WH3, {'FBA美西':(820,795),'FBA欧洲':(640,618),'墨西哥海外仓':(310,295)}, 85),
 'BF-150':  (WH3, {'FBA美西':(430,415),'FBA欧洲':(380,372),'墨西哥海外仓':(150,148)}, 42),
 'FW-80':   (WH3, {'FBA美西':(960,935),'FBA欧洲':(720,705),'墨西哥海外仓':(380,372)}, 60),
 'BB-1000': (['FBA美西','FBA欧洲'], {'FBA美西':(68,61),'FBA欧洲':(55,52)}, 18),
 'BS-4P':   (['FBA美西','FBA欧洲'], {'FBA美西':(120,112),'FBA欧洲':(95,90)}, 15),
 'NB-Pull': (WH3, {'FBA美西':(410,407),'FBA欧洲':(330,329),'墨西哥海外仓':(180,179)}, 48),
 # ---- 阻断型（系统=0，实盘>0）----
 'TK-100':  (WH3, {'FBA美西':(0,28),'FBA欧洲':(0,12),'墨西哥海外仓':(0,8)}, 25),
 'CM-90':   (['FBA美西','FBA欧洲'], {'FBA美西':(0,15),'FBA欧洲':(0,7)}, 9),
 'SC-250':  (WH3, {'FBA美西':(0,22),'FBA欧洲':(0,18),'墨西哥海外仓':(0,9)}, 20),
 # ---- 低估型（0<系统<实盘）----
 'NB-DB02': (WH3, {'FBA美西':(560,640),'FBA欧洲':(430,505),'墨西哥海外仓':(210,260)}, 55),
 'BF-250':  (WH3, {'FBA美西':(300,345),'FBA欧洲':(260,305),'墨西哥海外仓':(110,135)}, 30),
 'MP-60':   (['FBA美西','FBA欧洲'], {'FBA美西':(150,185),'FBA欧洲':(120,155)}, 22),
 # ---- 正常（系统=实盘）----
 'MB-300':  (['FBA美西','FBA欧洲'], {'FBA美西':(95,95),'FBA欧洲':(80,80)}, 14),
 'HT-01':   (['FBA美西','FBA欧洲'], {'FBA美西':(140,140),'FBA欧洲':(110,110)}, 11),
 'NP-01':   (['FBA美西','FBA欧洲'], {'FBA美西':(75,75),'FBA欧洲':(60,60)}, 8),
 'BS-300':  (WH3, {'FBA美西':(520,520),'FBA欧洲':(400,400),'墨西哥海外仓':(210,210)}, 26),
 'CM-50':   (WH3, {'FBA美西':(480,480),'FBA欧洲':(370,370),'墨西哥海外仓':(190,190)}, 24),
 'FM-02':   (WH3, {'FBA美西':(60,60),'FBA欧洲':(48,48),'墨西哥海外仓':(22,22)}, 7),
 'SW-60':   (WH3, {'FBA美西':(85,85),'FBA欧洲':(66,66),'墨西哥海外仓':(30,30)}, 10),
 'PT-03':   (WH3, {'FBA美西':(110,110),'FBA欧洲':(88,88),'墨西哥海外仓':(40,40)}, 12),
 'CS-200':  (['FBA美西','FBA欧洲'], {'FBA美西':(52,52),'FBA欧洲':(44,44)}, 6),
}
SKU_ORDER = list(SKU_STOCK.keys())
assert len(SKU_ORDER) == 21

def price_of(code):
    return W36.SKU[code][2]

def name_of(code):
    return W36.SKU[code][0]

# ============ 生成订单流水 ============
order_rows = []
win_orders = {}   # sku -> 窗口订单件数合计
for code in SKU_ORDER:
    whs, stock, daily = SKU_STOCK[code]
    share = SHARE3 if len(whs) == 3 else SHARE2
    blocked = all(v[0] == 0 for v in stock.values())
    for wh in whs:
        for day in DAYS:
            if blocked and day in WINDOW_DAYS:
                units = 0
            else:
                units = round(daily * share[wh] * DAY_F[day] * random.uniform(0.9, 1.1))
            gmv = round(units * price_of(code) * random.uniform(0.95, 1.05), 2)
            order_rows.append([code, name_of(code), wh, day, units, gmv])
            if day in WINDOW_DAYS:
                win_orders[code] = win_orders.get(code, 0) + units

# ============ 影响判定（IS-01~IS-05） ============
results = {}
for code in SKU_ORDER:
    whs, stock, daily = SKU_STOCK[code]
    over = sum(max(0, stock[wh][0]-stock[wh][1]) for wh in whs)          # 超卖敞口
    under = sum(max(0, stock[wh][1]-stock[wh][0]) for wh in whs)         # 低估敞口
    sys_tot = sum(stock[wh][0] for wh in whs)
    phy_tot = sum(stock[wh][1] for wh in whs)
    blocked = (sys_tot == 0 and phy_tot > 0)
    underest = (sys_tot > 0 and sys_tot < phy_tot)
    # IS-02 超卖取消
    cancel = min(over, win_orders.get(code, 0)) if over > 0 else 0
    # IS-03 阻断损失
    if blocked:
        lost = min(phy_tot, round(daily * IMPACT_DAYS))
    else:
        lost = 0
    price = price_of(code)
    cancel_amt = round(cancel * price, 2)
    lost_amt = round(lost * price, 2)
    fee = round(cancel * CANCEL_FEE, 2)
    # IS-05 绩效预警
    wo = win_orders.get(code, 0)
    ratio = (cancel / wo * 100) if wo else 0
    cancel_warn = (cancel >= 10) or (wo > 0 and ratio >= 5)
    demand_est = daily * IMPACT_DAYS
    lost_warn = blocked and (lost >= 10 or lost >= demand_est * 0.5)
    if over > 0:
        arche = '超卖型'
    elif blocked:
        arche = '阻断型'
    elif underest:
        arche = '低估型'
    else:
        arche = '正常'
    results[code] = dict(whs=whs, stock=stock, daily=daily, over=over, under=under,
                         sys_tot=sys_tot, phy_tot=phy_tot, blocked=blocked,
                         underest=underest, win_orders=win_orders.get(code,0),
                         cancel=cancel, lost=lost, price=price,
                         cancel_amt=cancel_amt, lost_amt=lost_amt, fee=fee,
                         ratio=round(ratio,2), cancel_warn=cancel_warn, lost_warn=lost_warn,
                         arche=arche)

tot_cancel = sum(r['cancel'] for r in results.values())
tot_lost = sum(r['lost'] for r in results.values())
tot_cancel_amt = round(sum(r['cancel_amt'] for r in results.values()),2)
tot_lost_amt = round(sum(r['lost_amt'] for r in results.values()),2)
tot_fee = round(sum(r['fee'] for r in results.values()),2)
tot_amt = round(tot_cancel_amt + tot_lost_amt + tot_fee, 2)
warn_skus = [c for c,r in results.items() if r['cancel_warn'] or r['lost_warn']]
print('cancel=%d lost=%d amt=%.2f warns=%s' % (tot_cancel, tot_lost, tot_amt, warn_skus))
for c in SKU_ORDER:
    r = results[c]
    print(c, r['arche'], 'over=%d under=%d blocked=%s winO=%d cancel=%d lost=%d ratio=%.1f%% warn=%s/%s' % (
        r['over'], r['under'], r['blocked'], r['win_orders'], r['cancel'], r['lost'], r['ratio'], r['cancel_warn'], r['lost_warn']))

json.dump({'results': {c: {k: v for k, v in results[c].items() if k != 'stock'} | {'stock': {w: list(v) for w, v in results[c]['stock'].items()}} for c in SKU_ORDER},
           'window_orders': win_orders,
           'totals': {'cancel': tot_cancel, 'lost': tot_lost, 'cancel_amt': tot_cancel_amt,
                      'lost_amt': tot_lost_amt, 'fee': tot_fee, 'total': tot_amt},
           'warn_skus': warn_skus},
          open(TMP/'derived.json', 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 事件说明与SKU清单 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '事件说明'
meta = [
 ['事件编号','INC-2025-1030-01'],
 ['事件名称','WMS-ERP库存同步任务失败'],
 ['故障起点','2025-10-30 02:00（每日库存同步批任务失败，未告警）'],
 ['发现时点','2025-10-31 18:00（盘点差异预警触发人工核查）'],
 ['修复时点','2025-11-01 06:00（同步任务补跑+全量校验完成）'],
 ['影响期','2025-10-30~2025-10-31（2天，系统库存与实盘不一致窗口）'],
 ['影响范围','海外履约三仓：FBA美西、FBA欧洲、墨西哥海外仓；对应Amazon US/DE/UK、Shopify US/EU、TikTok Shop US、MercadoLibre MX前台库存显示'],
 ['不受影响范围','国内天猫国际/京东国际（独立ERP链路）、杭州仓（国内履约）'],
 ['受影响SKU数','21个（见SKU清单sheet）'],
 ['事件类型','数据同步故障（库存域）'],
]
style_sheet(ws, ['项目','内容'], meta, [16,110],
    '棉朵BloomBaby · 库存同步事件说明（INC-2025-1030-01）',
    notes=['口径：影响期=系统库存失真窗口2025-10-30~10-31共2天；实盘可售库存以2025-10-31盘点为准；系统可售库存为同步中断期间渠道展示值。'])
ws2 = wb.create_sheet('受影响SKU清单')
style_sheet(ws2, ['SKU编码','商品名称','一级类目','二级类目','建议零售价(USD)','履约仓数','周均日销量(件)'],
    [[c, name_of(c), W36.SKU[c][3], W36.SKU[c][4], price_of(c), len(SKU_STOCK[c][0]), SKU_STOCK[c][2]] for c in SKU_ORDER],
    [10,20,10,10,16,10,16],
    '受影响SKU清单（21个）',
    notes=['口径：履约仓数=该SKU在海外三仓的供货节点数；周均日销量=近4周全渠道日均件数（附件02同名列一致）。'])
wb.save(ATT/'附件01_库存同步事件说明与SKU清单.xlsx')

# ============ 附件02 分仓库存对照 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '分仓库存对照'
inv_rows = []
for c in SKU_ORDER:
    whs, stock, daily = SKU_STOCK[c]
    for wh in whs:
        s, p = stock[wh]
        inv_rows.append([c, name_of(c), wh, s, p, s-p, daily, price_of(c)])
style_sheet(ws, ['SKU编码','商品名称','履约仓','系统可售库存(件)','实盘可售库存(件)','系统-实盘差异(件)','周均日销量(件/日)','建议零售价(USD)'],
    inv_rows, [10,20,14,16,16,18,16,14],
    '棉朵BloomBaby · 分仓库存对照表（2025-10-31盘点 vs 系统值）',
    notes=['口径：系统可售库存=同步中断期间渠道展示值（10-30 02:00后冻结并错误扣减）；实盘可售库存=2025-10-31人工盘点值；差异=系统-实盘，正值=系统虚高（超卖敞口），负值=系统偏低（低估敞口）；周均日销量=近4周全渠道日均件数。'])
wb.save(ATT/'附件02_分仓库存对照表.xlsx')

# ============ 附件03 订单流水 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '订单流水'
style_sheet(ws, ['SKU编码','商品名称','履约仓','日期','订单件数(件)','GMV(USD)'],
    order_rows, [10,20,14,12,14,12],
    '棉朵BloomBaby · 事件窗口订单流水（2025-10-28~10-31，按SKU×仓×日聚合）',
    notes=['口径：订单件数=该SKU在该履约仓当日成交件数（1订单=1件简化口径见附件04 IS-02）；GMV已按2025-10月均汇率折算USD；阻断型SKU在影响期（10-30~10-31）系统库存=0故订单件数=0；10-28/29为故障前正常日。'])
wb.save(ATT/'附件03_事件窗口订单流水.xlsx')

# ============ 附件04 核算规则 ============
RULES = [
 ('IS-01','敞口与SKU分类','按SKU×仓计算差异=系统可售-实盘可售（附件02）。SKU级判定：①超卖敞口=Σ仓max(0,差异)；②阻断型=Σ系统可售=0且Σ实盘可售>0；③低估型=Σ系统可售>0且Σ系统可售<Σ实盘可售；④正常=各仓差异=0。低估型不计当期损失，列入补货与盘点风险提示。','附件02库存对照'),
 ('IS-02','被迫取消订单','超卖型SKU被迫取消订单=min(超卖敞口合计件数, 窗口订单件数合计)；窗口=2025-10-30~10-31，订单件数取附件03按SKU汇总；1订单=1件简化口径；取消订单为保守估计（敞口为系统虚增库存上限，窗口订单为候选全集，取小者）。','附件02+附件03'),
 ('IS-03','阻断损失订单','阻断型SKU损失订单=min(Σ实盘可售件数, 周均日销量×影响期天数)；影响期天数=2（2025-10-30~10-31）；周均日销量取附件02同名列；损失订单为反事实需求估计（系统显示缺货阻断的潜在销量）。','附件02周均日销量'),
 ('IS-04','金额核算','取消损失金额=被迫取消订单×建议零售价；阻断损失金额=损失订单×建议零售价；取消处理成本=被迫取消订单×2.5USD/单（客服人工+物流退回）；报告合计损失=取消损失金额+阻断损失金额+取消处理成本。零售价取附件02。','附件02零售价列'),
 ('IS-05','绩效预警','①取消预警：SKU被迫取消订单≥10件，或取消订单占窗口订单件数≥5%；②缺货预警：阻断型SKU损失订单≥10件，或≥周均日销量×影响期天数的50%。命中任一即列入绩效预警清单并注明预警类型。','本规则'),
 ('IS-06','汇总口径','报告汇总=超卖型SKU数/被迫取消订单合计/阻断型SKU数/阻断损失订单合计/低估型SKU数/正常SKU数/取消损失金额/阻断损失金额/处理成本/合计损失金额/绩效预警SKU清单；合计损失金额=三项金额加总须与明细一致。','本规则'),
 ('IS-07','数据权威','库存数值以附件02盘点值为准；订单件数以附件03为准；差异非零的SKU×仓条目须在分仓差异明细中逐条列示；附件01仅提供事件背景不提供库存数值。','附件02/03'),
]
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '核算规则'
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,18,95,22],
    '棉朵BloomBaby · 库存同步故障影响核算规则（IS-01~IS-07，供应链中心2025-11-01版）',
    notes=['适用范围：INC-2025-1030-01库存同步故障；判定顺序：IS-01分类→IS-02/03数量核算→IS-04金额→IS-05预警→IS-06汇总→IS-07权威。'])
wb.save(ATT/'附件04_影响核算规则.xlsx')

# ============ 附件05 渠道履约映射与绩效口径 ============
MAP = [
 ('FBA美西','Amazon US、Shopify US、TikTok Shop US、天猫国际(补货)','北美站前台库存'),
 ('FBA欧洲','Amazon DE、Amazon UK、Shopify EU','欧洲站前台库存'),
 ('墨西哥海外仓','MercadoLibre MX','墨西哥站前台库存'),
 ('杭州仓','天猫国际、京东国际、海外仓补货','国内履约，不在本次故障影响范围'),
]
PERF = [
 ('取消预警-单量','SKU被迫取消订单≥10件','IS-05①'),
 ('取消预警-占比','SKU取消订单/窗口订单件数≥5%','IS-05①'),
 ('缺货预警-单量','阻断型SKU损失订单≥10件','IS-05②'),
 ('缺货预警-占比','阻断损失≥周均日销量×影响期天数的50%','IS-05②'),
 ('店铺绩效背景','Amazon店铺取消率>2%或缺货率>2%将触发绩效扣分；本次为SKU级预警，店铺级影响需按渠道拆分订单后另行评估','背景说明'),
]
wb = __import__('openpyxl').Workbook()
ws = wb.active; ws.title = '履约映射'
style_sheet(ws, ['履约仓','对应前台渠道','说明'], MAP, [14,60,30],
    '渠道-履约仓映射（2025-11-01）',
    notes=['口径：前台渠道库存显示由对应履约仓库存同步驱动；杭州仓服务国内渠道与海外补货，不在本次海外同步故障影响范围。'])
ws2 = wb.create_sheet('绩效口径')
style_sheet(ws2, ['预警类型','判定阈值','规则依据'], PERF, [18,70,12],
    '渠道绩效口径与预警阈值',
    notes=['口径：预警为SKU级判定；店铺级绩效影响（Amazon ODR/缺货率）需渠道拆分订单后评估，本表仅给阈值背景。'])
wb.save(ATT/'附件05_渠道履约映射与绩效口径.xlsx')

# ============ 交付物 ============
wbk = __import__('openpyxl').Workbook()
w = wbk.active; w.title = 'SKU影响判定总表'
HDR = ['SKU编码','商品名称','品类','履约仓数','超卖敞口(件)','阻断判定','低估敞口(件)','窗口订单(件)','被迫取消(单)','阻断损失(单)','取消损失(USD)','阻断损失(USD)','取消占比%','影响类型','绩效预警','预警类型']
CAT = {c: W36.SKU[c][3]+'/'+W36.SKU[c][4] for c in SKU_ORDER}
drows = []
for c in SKU_ORDER:
    r = results[c]
    wt = []
    if r['cancel_warn']: wt.append('取消预警')
    if r['lost_warn']: wt.append('缺货预警')
    drows.append([c, name_of(c), CAT[c], len(r['whs']), r['over'],
                  '是' if r['blocked'] else '否', r['under'], r['win_orders'],
                  r['cancel'], r['lost'], r['cancel_amt'], r['lost_amt'],
                  r['ratio'], r['arche'], '是' if wt else '否', '、'.join(wt) if wt else '—'])
style_sheet(w, HDR, drows, [10,20,10,10,12,10,12,12,12,12,14,14,10,10,10,16],
    '棉朵BloomBaby · 库存同步故障SKU影响判定总表（基准日2025-11-01）',
    notes=['判定口径见附件04 IS-01~IS-07；超卖敞口/低估敞口按分仓差异汇总；阻断判定=Σ系统可售=0且Σ实盘>0。'])

w = wbk.create_sheet('分仓库存差异明细')
det = []
for c in SKU_ORDER:
    whs, stock, daily = SKU_STOCK[c]
    for wh in whs:
        s, p = stock[wh]
        diff = s - p
        det.append([c, name_of(c), wh, s, p, diff,
                    '超卖敞口' if diff > 0 else ('低估敞口' if diff < 0 else '一致'), daily, price_of(c)])
style_sheet(w, ['SKU编码','商品名称','履约仓','系统可售(件)','实盘可售(件)','差异(件)','敞口方向','周均日销量(件/日)','零售价(USD)'],
    det, [10,20,14,12,12,10,12,14,12],
    '分仓库存差异明细（差异≠0条目全列示，IS-07）',
    notes=['差异=系统-实盘；正值=系统虚高（超卖敞口），负值=系统偏低（低估敞口）。'])

w = wbk.create_sheet('订单与损失核算')
calc = []
for c in SKU_ORDER:
    r = results[c]
    if r['arche'] in ('超卖型', '阻断型'):
        calc.append([c, name_of(c), r['win_orders'], r['over'], r['phy_tot'] if r['blocked'] else '—',
                     r['daily'], r['cancel'], r['lost'], r['cancel_amt'], r['lost_amt'], r['fee']])
style_sheet(w, ['SKU编码','商品名称','窗口订单(件)','超卖敞口(件)','实盘可售合计(件)','周均日销量','被迫取消(单)','阻断损失(单)','取消损失(USD)','阻断损失(USD)','处理成本(USD)'],
    calc, [10,20,14,14,18,12,12,12,14,14,14],
    '订单与损失核算明细（超卖型+阻断型SKU）',
    notes=['被迫取消=min(超卖敞口,窗口订单)（IS-02）；阻断损失=min(实盘可售,周均日销量×2)（IS-03）；处理成本=取消×2.5USD（IS-04）。'])

w = wbk.create_sheet('绩效预警清单')
warn_rows = []
for c in warn_skus:
    r = results[c]
    warn_rows.append([c, name_of(c), r['arche'],
                      f"取消{r['cancel']}单/占比{r['ratio']}%" if r['cancel_warn'] else '—',
                      f"阻断损失{r['lost']}单" if r['lost_warn'] else '—',
                      '取消预警' if r['cancel_warn'] else '', '缺货预警' if r['lost_warn'] else ''])
style_sheet(w, ['SKU编码','商品名称','影响类型','取消指标','缺货指标','预警1','预警2'],
    warn_rows, [10,20,10,26,18,12,12],
    '渠道绩效预警清单（IS-05）',
    notes=['取消预警=取消≥10单或占比≥5%；缺货预警=损失≥10件或≥周均日销×2的50%；店铺级影响另行评估（附件05）。'])

w = wbk.create_sheet('汇总统计')
arche_cnt = {}
for r in results.values(): arche_cnt[r['arche']] = arche_cnt.get(r['arche'],0)+1
style_sheet(w, ['统计项','数值','口径'],
    [['受影响SKU总数',21,'附件01清单'],
     ['超卖型SKU数',arche_cnt.get('超卖型',0),'IS-01①'],
     ['阻断型SKU数',arche_cnt.get('阻断型',0),'IS-01②'],
     ['低估型SKU数',arche_cnt.get('低估型',0),'IS-01③'],
     ['正常SKU数',arche_cnt.get('正常',0),'IS-01④'],
     ['被迫取消订单合计(单)',tot_cancel,'IS-02'],
     ['阻断损失订单合计(单)',tot_lost,'IS-03'],
     ['取消损失金额(USD)',tot_cancel_amt,'IS-04'],
     ['阻断损失金额(USD)',tot_lost_amt,'IS-04'],
     ['取消处理成本(USD)',tot_fee,'取消×2.5'],
     ['合计损失金额(USD)',tot_amt,'三项加总'],
     ['绩效预警SKU数',len(warn_skus),'IS-05：取消预警5+缺货预警3=8']],
    [26,14,60], '汇总统计',
    notes=['计数须与SKU影响判定总表/订单与损失核算一致（IS-06）。'])
wbk.save(DEL/'库存同步故障业务影响分析报告.xlsx')
print('deliverable saved')
