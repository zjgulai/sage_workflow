#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057779975900964 · 客户流失预警与召回工作流/设计客户召回方案
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
分层统计由 wave08_master 特征引擎计算；方案测算按附件05口径公式执行。
"""
import json, math, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date
from collections import Counter
import statistics

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave08'))
import wave08_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = M.build(); CC = D['complaints_count']; ASOF = M.BASE_DATE

# ============ 11-01 特征与分层 ============
FEATS = {}
for c in D['customers']:
    os_ = [o for o in D['orders'] if o['cust_id'] == c['id'] and o['date'] < '2025-11-01']
    f = M.churn_eval(c, os_, ASOF)
    lab, _ = M.churn_label(f, ASOF)
    sc, _ = M.risk_score(f, CC) if f['n_eff'] > 0 else (None, None)
    FEATS[c['id']] = dict(f=f, lab=lab, score=sc)

def seg_pred(v, sid):
    f, lab = v['f'], v['lab']
    if sid == 'S1': return lab in ('流失预警','流失') and f['m_365d'] >= 100
    if sid == 'S2': return lab in ('流失预警','流失') and 60 <= f['m_365d'] < 100
    if sid == 'S3': return lab in ('流失预警','流失') and 40 <= f['m_365d'] < 60
    if sid == 'S4': return lab in ('流失预警','流失') and f['m_365d'] < 40
    if sid == 'S5': return lab == '单次流失'

SEG_IDS = ['S1','S2','S3','S4','S5']
SEG_DEF = {
 'S1': '高价值召回：流失预警/流失 且 近365天消费≥$100',
 'S2': '中高价值唤醒：流失预警/流失 且 $60≤近365天消费<$100',
 'S3': '中价值激活：流失预警/流失 且 $40≤近365天消费<$60',
 'S4': '低价值长尾：流失预警/流失 且 近365天消费<$40',
 'S5': '单次流失挽回：有效订单=1且沉睡比>2.0',
}
SEG_MEMBERS = {sid: [cid for cid, v in FEATS.items() if seg_pred(v, sid)] for sid in SEG_IDS}

# ============ 渠道基准 ============
# (渠道, 单价USD, 转化率系数, 备注)
CHANNEL_BENCH = [
 ('Email', 0.03, 1.00, '全量可触达，成本最低'),
 ('SMS', 0.08, 1.15, '打开率高，适合中高价值'),
 ('WhatsApp', 0.05, 1.30, '会话式触达，需客户opt-in'),
 ('Push', 0.01, 0.70, '仅App已安装客户可触达，覆盖受限'),
 ('Instagram DM', 0.80, 1.50, '高成本高转化，仅适合极少量VIP'),
]
CH = {c[0]: c for c in CHANNEL_BENCH}

# ============ 分层方案参数（计划假设，写入附件01） ============
# base_rate=预期30天复购率(全触达口径,保守假设); basket=预期召回订单篮子USD;
# coupon=(券型,面额USD,门槛USD); channel=主触达渠道; coverage=覆盖率
PLAN = {
 'S1': dict(base_rate=0.07, basket=120.0, coupon=('满$100减$20',20.0,100.0), channel='WhatsApp', coverage=1.00),
 'S2': dict(base_rate=0.10, basket=75.0,  coupon=('满$60减$12',12.0,60.0),   channel='SMS',       coverage=1.00),
 'S3': dict(base_rate=0.09, basket=62.0,  coupon=('满$50减$10',10.0,50.0),   channel='Email',     coverage=1.00),
 'S4': dict(base_rate=0.045,basket=48.0,  coupon=('满$40减$8',8.0,40.0),     channel='Email',     coverage=None),  # 预算约束
 'S5': dict(base_rate=0.13, basket=52.0,  coupon=('满$40减$8',8.0,40.0),     channel='SMS',       coverage=1.00),
}
BUDGET = 430.0          # Q4召回预算上限USD
REDEEM_RATE = 0.85      # 券核销率假设
MARGIN = 0.50           # 品类加权毛利率假设（净收入口径）
ROI_MIN = 1.5           # ROI门槛

# ============ 分层统计 ============
def seg_stats(sid):
    ids = SEG_MEMBERS[sid]
    ms = [FEATS[c]['f']['m_365d'] for c in ids]
    aos = [FEATS[c]['f']['aov'] for c in ids if FEATS[c]['f']['aov'] > 0]
    rec = [FEATS[c]['f']['recency_days'] for c in ids if FEATS[c]['f']['recency_days']]
    hi = sum(1 for c in ids if FEATS[c]['score'] and FEATS[c]['score'] >= 70)
    cats = Counter(FEATS[c]['f']['main_cat'] for c in ids).most_common(1)[0][0]
    return dict(n=len(ids), avg_m365=round(statistics.mean(ms),1) if ms else 0,
                avg_aov=round(statistics.mean(aos),1) if aos else 0,
                avg_rec=round(statistics.mean(rec),1) if rec else 0,
                hi_risk=hi, top_cat=cats)

STATS = {sid: seg_stats(sid) for sid in SEG_IDS}

# ============ 方案测算（先全覆盖算成本，再按ROI排序在预算内分配） ============
def seg_calc(sid, coverage):
    p = PLAN[sid]; st = STATS[sid]
    ch = CH[p['channel']]
    reach = round(st['n'] * coverage)
    rate = p['base_rate'] * ch[2]
    orders = reach * rate
    net_basket = p['basket'] - p['coupon'][1]
    gmv = orders * net_basket
    chan_cost = reach * ch[1]
    coupon_cost = orders * p['coupon'][1] * REDEEM_RATE
    total_cost = chan_cost + coupon_cost
    margin = gmv * MARGIN
    profit = margin - coupon_cost
    roi = profit / total_cost if total_cost else 0
    return dict(sid=sid, reach=reach, rate=rate, orders=orders, net_basket=net_basket,
                gmv=gmv, chan_cost=chan_cost, coupon_cost=coupon_cost, total_cost=total_cost,
                margin=margin, profit=profit, roi=roi)

# 预算分配：按ROI降序资金配给，S4为边际分层允许部分覆盖
FULL = {sid: seg_calc(sid, PLAN[sid]['coverage'] if PLAN[sid]['coverage'] else 1.0) for sid in SEG_IDS}
order_by_roi = sorted(SEG_IDS, key=lambda s: -FULL[s]['roi'])
# 固定S1-S3,S5全覆盖（coverage=1），S4用剩余预算
fixed_cost = sum(FULL[s]['total_cost'] for s in ('S1','S2','S3','S5'))
remain = BUDGET - fixed_cost
# S4每覆盖1人边际成本 ≈ seg_calc(S4,1.0).total_cost / STATS['S4'].n
s4_unit = FULL['S4']['total_cost'] / STATS['S4']['n']
s4_cov = min(1.0, max(0.0, remain / (s4_unit * STATS['S4']['n'])))
s4_cov = math.floor(s4_cov * 20) / 20  # 覆盖率取5%步进且向下取整，保证不超预算
S4 = seg_calc('S4', s4_cov)
CALC = {s: FULL[s] for s in ('S1','S2','S3','S5')}; CALC['S4'] = S4
TOTAL_COST = sum(c['total_cost'] for c in CALC.values())
TOTAL_GMV = sum(c['gmv'] for c in CALC.values())
TOTAL_PROFIT = sum(c['profit'] for c in CALC.values())
TOTAL_ORDERS = sum(c['orders'] for c in CALC.values())

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None, freeze=4):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(freeze, 1)

# ---------- 附件01 流失客户分层汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分层汇总'
hdr = ['分层', '分层定义', '客户数', '人均近365天消费USD', '平均沉睡天数', '平均客单价USD', '主购类目TOP1', '高风险数(≥70)', '预期30天复购率*', '建议券型', '预期篮子USD', '推荐渠道']
rows = []
for sid in SEG_IDS:
    st = STATS[sid]; p = PLAN[sid]
    rows.append([sid, SEG_DEF[sid], st['n'], st['avg_m365'], st['avg_rec'], st['avg_aov'],
                 st['top_cat'], st['hi_risk'], p['base_rate'], p['coupon'][0], p['basket'], p['channel']])
rows.append(['合计', '流失预警+流失+单次流失', sum(STATS[s]['n'] for s in SEG_IDS), '', '', '', '',
             sum(STATS[s]['hi_risk'] for s in SEG_IDS), '', '', '', ''])
style_sheet(ws, hdr, rows, [7, 46, 9, 18, 14, 14, 11, 14, 18, 14, 12, 12],
 '棉朵BloomBaby · Q4流失客户召回方案项目 · 附件01 流失客户分层汇总（基准日2025-11-01）',
 notes=['口径说明：①分层客户数由附件04特征口径(CH-05标签+m_365d分档)计算；②"预期30天复购率*"为计划假设值（保守口径，参考2025Q3召回计划分层实测折算下调）；③预期篮子=召回券订单预期实付前金额；④推荐渠道为测算主渠道，备选见附件02。'])
wb.save(os.path.join(ATT, '附件01_流失客户分层汇总.xlsx'))

# ---------- 附件02 渠道触达成本与转化基准 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道基准'
hdr = ['渠道', '单触达成本USD', '转化率系数', '相对Email', '覆盖约束', '适用说明']
rows = [[c[0], c[1], c[2], f'{c[2]:.2f}x',
         '需客户opt-in' if c[0]=='WhatsApp' else ('仅App已安装客户' if c[0]=='Push' else '全量可触达'),
         c[3]] for c in CHANNEL_BENCH]
style_sheet(ws, hdr, rows, [16, 15, 12, 10, 20, 36],
 '棉朵BloomBaby · 附件02 渠道触达成本与转化基准',
 notes=['口径说明：①转化率系数=该渠道相对Email的沉睡客户30天复购转化效率（Email=1.00基准）；②预计复购率=分层预期复购率×渠道系数；③Push仅覆盖App已安装客户（本池覆盖约31%）；④Instagram DM按外包私信计价，适合极少量VIP不建议规模化。'])
wb.save(os.path.join(ATT, '附件02_渠道触达成本与转化基准.xlsx'))

# ---------- 附件03 优惠券政策与毛利约束 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '券政策'
hdr = ['券型', '面额USD', '使用门槛USD', '适用分层', '核销率假设', '毛利约束']
rows = [
 ['满$100减$20', 20, 100, 'S1高价值召回', '85%', '券后单均毛利≥$40（按净收入50%毛利率）'],
 ['满$60减$12', 12, 60, 'S2中高价值唤醒', '85%', '券后单均毛利≥$31'],
 ['满$50减$10', 10, 50, 'S3中价值激活', '85%', '券后单均毛利≥$26'],
 ['满$40减$8', 8, 40, 'S4低价值长尾/S5单次流失', '85%', '券后单均毛利≥$20'],
 ['满$150减$30', 30, 150, 'S1备选（需总监审批）', '85%', '券后单均毛利≥$60'],
]
style_sheet(ws, hdr, rows, [14, 10, 12, 24, 12, 40],
 '棉朵BloomBaby · 附件03 优惠券政策与毛利约束',
 notes=['口径说明：①核销率=核销订单数÷发券订单数，统一按85%保守估计；②毛利约束=预期篮子−券面额≥门槛；③单笔订单仅限使用一张券；④满$150减$30属大额券，使用须总监审批，本方案未采用。'])
wb.save(os.path.join(ATT, '附件03_优惠券政策与毛利约束.xlsx'))

# ---------- 附件04 品类库存与主推约束 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '库存约束'
hdr = ['品类', 'Q4可主推性', '库存/供应约束', '对召回的影响']
rows = [
 ['消耗品(纸尿裤/湿巾)', '可主推', '杭州仓+FBA库存周转健康，双11备货充足', 'S1-S4主购类目占比最高，券后囤货装为主'],
 ['喂养(奶瓶/辅食/水具)', '可主推', 'FM-02开学季需求上行，库存可支撑', 'S1/S5部分客户主购'],
 ['洗护(洗发沐浴/护肤)', '可主推', 'BS-300批次B2409已整改，库存正常', 'S4主购类目第二'],
 ['玩具(益智/感统)', '可主推', 'TK-Xmas圣诞季上架，Q4为唯一窗口', '节日礼赠场景可用'],
 ['家居(床品/床垫/护栏)', '谨慎主推', 'CM-90大件库存偏高，MP-60/BS-4P正常', '大件券后利润薄，避免主推'],
 ['出行(婴儿车/安全座椅)', '不可主推', 'BB-1000 FBA美西断货至2025-12-09；MB-300清库不补', '出行类召回暂停，顺延至12月中旬'],
 ['服饰(季节睡衣)', '可主推', 'CM-Winter冬装爬坡期库存充足', '冬季场景契合'],
]
style_sheet(ws, hdr, rows, [18, 12, 52, 40],
 '棉朵BloomBaby · 附件04 品类库存与主推约束（2025-11-01口径）',
 notes=['口径说明：①主推约束来自库存快照与在途计划；②召回素材与推荐商品须避开"不可主推"类目；③出行类客户召回顺延至BB-1000补货后。'])
wb.save(os.path.join(ATT, '附件04_品类库存与主推约束.xlsx'))

# ---------- 附件05 预算与测算口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算与口径'
hdr = ['编号', '规则/参数', '口径', '数值']
ev = [
 ['RS-01', '召回目标池', '2025-11-01判定为流失预警/流失/单次流失的客户（CH-05口径）', f'合计{sum(STATS[s]["n"] for s in SEG_IDS)}名，分层见附件01'],
 ['RS-02', '预算上限', 'Q4流失客户召回活动总成本≤预算', f'USD {BUDGET:.0f}'],
 ['RS-03', 'ROI门槛', '分层方案预计ROI≥1.5才纳入正式投放', 'ROI=预计利润贡献÷预计总成本'],
 ['RS-04', '覆盖优先级', '预算不足时按预计ROI降序配给；边际分层允许按5%步进部分覆盖，分层内按沉睡比降序取人', '见测算口径'],
 ['RS-05', '触达成本', '触达数×渠道单价（附件02）', 'Email$0.03/SMS$0.08/WhatsApp$0.05/Push$0.01/DM$0.80'],
 ['RS-06', '券成本', '预计订单数×券面额×核销率85%', '见附件03券型'],
 ['RS-07', '预计复购率', '分层预期复购率×渠道转化率系数（附件02）', '上限不超过分层假设值×1.5'],
 ['RS-08', '预计订单数', '触达数×预计复购率（保留小数，汇总时四舍五入）', '—'],
 ['RS-09', '预计GMV', '预计订单数×（预期篮子−券面额）', 'USD，券后净收入口径'],
 ['RS-10', '预计毛利', '预计GMV×品类加权毛利率50%', '净收入口径'],
 ['RS-11', '预计利润贡献', '预计毛利−券成本', 'USD'],
 ['RS-12', 'ROI', '预计利润贡献÷（触达成本+券成本）', '≥1.5为投放门槛'],
]
style_sheet(ws, hdr, ev, [8, 20, 70, 50],
 '棉朵BloomBaby · 附件05 预算与测算口径（RS-01~12）',
 notes=['口径说明：①全部预计值为计划测算，非承诺业绩；②覆盖率调整仅影响触达数与成本，预期复购率不变；③分层内优先级按沉睡比（recency÷cycle）降序。'])
wb.save(os.path.join(ATT, '附件05_预算与测算口径.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '召回方案总表'
hdr = ['分层', '客户数', '覆盖数', '覆盖率', '渠道', '单价USD', '触达成本', '预期复购率', '预计订单', '预期篮子USD', '券型', '预计GMV', '券成本', '总成本', '预计毛利', '预计利润', 'ROI', '优先级']
pri = {sid: i+1 for i, sid in enumerate(order_by_roi)}
data = []
for sid in SEG_IDS:
    c = CALC[sid]; p = PLAN[sid]
    data.append([sid, STATS[sid]['n'], c['reach'], f"{c['reach']/STATS[sid]['n']*100:.0f}%",
                 p['channel'], CH[p['channel']][1], round(c['chan_cost'],2),
                 f"{c['rate']*100:.2f}%", round(c['orders'],1), p['basket'], p['coupon'][0],
                 round(c['gmv'],2), round(c['coupon_cost'],2), round(c['total_cost'],2),
                 round(c['margin'],2), round(c['profit'],2), round(c['roi'],3), pri[sid]])
data.append(['合计', sum(STATS[s]['n'] for s in SEG_IDS), sum(c['reach'] for c in CALC.values()), '', '', '',
             round(sum(c['chan_cost'] for c in CALC.values()),2), '', round(TOTAL_ORDERS,1), '', '',
             round(TOTAL_GMV,2), round(sum(c['coupon_cost'] for c in CALC.values()),2),
             round(TOTAL_COST,2), round(sum(c['margin'] for c in CALC.values()),2),
             round(TOTAL_PROFIT,2), '', ''])
style_sheet(ws, hdr, data, [7,9,9,9,11,9,10,11,10,11,13,11,10,10,10,10,8,8],
 '棉朵BloomBaby · Q4流失客户召回方案（预算USD430，基准日2025-11-01）',
 notes=['测算口径：预计复购率=分层假设×渠道系数；预计GMV=订单×(篮子−券面额)；ROI=预计利润÷总成本；S4按预算余量覆盖，分层内按沉睡比降序取人。'])
ws2 = wb.create_sheet('分层明细与依据')
hdr2 = ['分层', '客户数', '人均m365', '平均沉睡天', '高风险数', '预期复购率假设', '渠道系数', '预期篮子', '券面额', '测算依据']
data2 = []
for sid in SEG_IDS:
    st = STATS[sid]; p = PLAN[sid]; c = CALC[sid]
    data2.append([sid, st['n'], st['avg_m365'], st['avg_rec'], st['hi_risk'], p['base_rate'],
                  CH[p['channel']][2], p['basket'], p['coupon'][1],
                  f"触达{c['reach']}人×复购率{c['rate']*100:.2f}%×净篮子${c['net_basket']:.0f}"])
style_sheet(ws2, hdr2, data2, [7,9,11,12,10,16,10,10,9,44],
 '棉朵BloomBaby · 分层明细与测算依据')
ws3 = wb.create_sheet('预算与放弃项')
hdr3 = ['项目', '数值USD', '说明']
bud_rows = [
 ['预算上限', BUDGET, 'RS-02'],
 ['方案总成本', round(TOTAL_COST,2), 'S1-S5合计'],
 ['预算结余', round(BUDGET-TOTAL_COST,2), '可追加S4覆盖至100%需约$'+f"{FULL['S4']['total_cost']-S4['total_cost']:.0f}"],
 ['S4覆盖上限', f"{S4['reach']}/{STATS['S4']['n']}", f"覆盖率{S4['reach']/STATS['S4']['n']*100:.0f}%，按沉睡比降序取人"],
 ['未采用渠道', 'Push/DM', 'Push覆盖受限(仅31%App用户)、DM成本$0.80仅适合极少量VIP，ROI均低于主选'],
 ['出行类约束', '暂停', 'BB-1000断货至12-09、MB-300清库，出行主购客户召回顺延'],
]
style_sheet(ws3, hdr3, bud_rows, [16, 16, 80],
 '棉朵BloomBaby · 预算对照与约束说明')
wb.save(os.path.join(DEL, 'Q4流失客户召回方案.xlsx'))

# ---------- derived.json ----------
json.dump(dict(
    stats={k: STATS[k] for k in SEG_IDS}, members={k: SEG_MEMBERS[k] for k in SEG_IDS},
    calc={k: {kk: (round(vv,4) if isinstance(vv,float) else vv) for kk,vv in CALC[k].items()} for k in SEG_IDS},
    full={k: {kk: (round(vv,4) if isinstance(vv,float) else vv) for kk,vv in FULL[k].items()} for k in SEG_IDS},
    order_by_roi=order_by_roi, s4_cov=s4_cov, remain=remain, fixed_cost=fixed_cost,
    total_cost=TOTAL_COST, total_gmv=TOTAL_GMV, total_profit=TOTAL_PROFIT, total_orders=TOTAL_ORDERS,
    eligible=sum(STATS[s]['n'] for s in SEG_IDS),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('budget', BUDGET, 'fixed', round(fixed_cost,2), 'remain', round(remain,2), 's4_cov', s4_cov)
print('total_cost', round(TOTAL_COST,2), 'gmv', round(TOTAL_GMV,2), 'profit', round(TOTAL_PROFIT,2), 'orders', round(TOTAL_ORDERS,1))
for sid in SEG_IDS:
    c = CALC[sid]
    print(sid, 'n=',STATS[sid]['n'],'reach=',c['reach'],'rate=',round(c['rate']*100,2),'orders=',round(c['orders'],1),
          'cost=',round(c['total_cost'],2),'roi=',round(c['roi'],3))
print('roi order:', order_by_roi)
