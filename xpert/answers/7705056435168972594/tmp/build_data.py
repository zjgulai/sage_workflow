#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056435168972594 · 客户分层与画像工作流/计算客户生命周期价值
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，基准日2025-11-01，订单历史2024-11~2025-10。
"""
import json, os, sys
from datetime import date, timedelta
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(os.path.dirname(HERE), '..', '..', '..', 'tmp'))
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave40_common as w

ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')

BASE_DATE = w.BASE_DATE  # 2025-11-01

customers, orders = w.gen_universe()
N = len(customers)

# ============ CLV 逐客户计算 ============
rows = []
for cid in sorted(customers):
    c = customers[cid]
    oc = w.cust_orders(orders, cid)
    m = w.clv_metrics(orders, cid)
    t = w.clv_T(m['n_valid'], m['act'])
    clv = w.compute_clv(m)
    rows.append(dict(cid=cid, reg_ch=c['reg_ch'], site=c['site'], reg_date=c['reg_date'],
                     member_id=c['member_id'] or '', contact=c['contact'] or '',
                     n_all=m['n_all'], n_valid=m['n_valid'], gmv=m['gmv'], nc=m['nc'],
                     months=m['months'], mu=m['mu'], days=m['days_since'], act=m['act'],
                     T=t, clv=clv, first=str(m['first']), last=str(m['last'])))
rows.sort(key=lambda r: -r['clv'])

total_clv = round(sum(r['clv'] for r in rows), 2)
avg_clv = round(total_clv / N, 2)
total_gmv = round(sum(r['gmv'] for r in rows), 2)
total_nc = round(sum(r['nc'] for r in rows), 2)
total_orders = sum(r['n_all'] for r in rows)
total_valid = sum(r['n_valid'] for r in rows)
n_refund = sum(1 for o in orders if o['status'] == '已退款')

# 活跃度分布
from collections import Counter
act_dist = Counter(r['act'] for r in rows)
# CLV 分层（CLV-007阈值）
def clv_tier(v):
    if v >= 600: return 'S级(≥$600)'
    if v >= 300: return 'A级($300~600)'
    if v >= 100: return 'B级($100~300)'
    return 'C级(<$100)'
tier_dist = Counter(clv_tier(r['clv']) for r in rows)
tier_order = ['S级(≥$600)', 'A级($300~600)', 'B级($100~300)', 'C级(<$100)']
tier_stats = {}
for t in tier_order:
    grp = [r for r in rows if clv_tier(r['clv']) == t]
    tier_stats[t] = dict(n=len(grp), pct=round(len(grp)/N*100, 1),
                         avg_clv=round(sum(r['clv'] for r in grp)/len(grp), 2) if grp else 0,
                         sum_clv=round(sum(r['clv'] for r in grp), 2))
# 渠道汇总
ch_stats = {}
for ch in w.CHANNELS:
    grp = [r for r in rows if r['reg_ch'] == ch]
    if not grp: continue
    ch_stats[ch] = dict(n=len(grp), total_clv=round(sum(r['clv'] for r in grp), 2),
                        avg_clv=round(sum(r['clv'] for r in grp)/len(grp), 2),
                        avg_gmv=round(sum(r['gmv'] for r in grp)/len(grp), 2))
# Top/Bottom
summary = dict(N=N, total_orders=total_orders, total_valid=total_valid, n_refund=n_refund,
               total_gmv=total_gmv, total_nc=total_nc, total_clv=total_clv, avg_clv=avg_clv,
               act_dist=dict(act_dist), tier_stats=tier_stats, ch_stats=ch_stats,
               top10=[(r['cid'], r['clv']) for r in rows[:10]],
               bottom5=[(r['cid'], r['clv']) for r in rows[-5:]],
               boundary=[(r['cid'], r['last'], r['days'], r['act'], r['clv']) for r in rows
                         if r['cid'] in ('CU-001','CU-065','CU-079','CU-084','CU-034','CU-059')])
print(json.dumps(summary, ensure_ascii=False, indent=1))
json.dump(dict(customers=customers, orders=orders, clv_rows=rows, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 附件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户ID', '注册渠道', '国家/站点', '注册日期', '会员ID', '联系方式(脱敏)']
data = [[r['cid'], r['reg_ch'], r['site'], r['reg_date'], r['member_id'], r['contact']] for r in rows]
w.style_sheet(ws, hdr, data, [10, 16, 10, 12, 10, 20],
    '棉朵BloomBaby · 客户生命周期价值核算 · 附件01 客户主数据（基准日2025-11-01）',
    notes=['口径说明：①注册渠道为客户首次接触品牌的渠道；②会员ID仅独立站注册/有独立站订单客户具备，缺失为空；③联系方式已脱敏，仅用于跨系统匹配，不作营销触达依据；④客户订单明细见附件02。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单号', '客户ID', '下单日期', '下单渠道', '金额(USD)', '商品件数', '订单状态']
data = [[o['oid'], o['cid'], o['date'], o['ch'], o['amt'], o['qty'], o['status']] for o in orders]
w.style_sheet(ws, hdr, data, [10, 10, 12, 16, 10, 10, 10],
    '棉朵BloomBaby · 客户生命周期价值核算 · 附件02 客户订单明细（2024-11-01~2025-10-31）',
    notes=['口径说明：①金额为USD口径，跨境订单已按2025-10均值汇率折算；②订单状态=已退款的订单不计入有效GMV与净贡献，但计入订单数与活跃月数判定（见附件04 CLV-002）；③下单渠道可与注册渠道不同（跨渠道复购）；④共448笔订单，覆盖全部100名客户全量历史，无截断。'])
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道经营口径'
hdr = ['渠道', '贡献率(净贡献利润率)', '退款率(历史退款占比)', '适用说明']
econ_rows = []
notes_map = {
    'Amazon US': '平台佣金+FBA履约+广告分摊后的净贡献利润率',
    'Amazon DE': '同Amazon US，欧元区站点',
    'Amazon UK': '同Amazon US，英国站',
    'TikTok Shop US': '平台佣金+达人分佣+履约成本后净贡献',
    'TikTok Shop UK': '同TikTok Shop US，英国站',
    'Mercado Libre': '平台佣金+跨境履约+本地支付成本后净贡献',
    '独立站': 'Shopify订阅+支付通道+仓储履约后净贡献，渠道成本最低',
    '天猫国际': '平台佣金+入仓履约成本后净贡献',
    '京东国际': '同天猫国际',
    '线下门店': '门店人工+租金分摊后的净贡献利润率最高',
}
for ch in w.CHANNELS:
    e = w.CH_ECON[ch]
    econ_rows.append([ch, e['contrib'], e['refund'], notes_map[ch]])
w.style_sheet(ws, hdr, econ_rows, [16, 22, 24, 50],
    '棉朵BloomBaby · 客户生命周期价值核算 · 附件03 渠道经营口径表（2025-10版）',
    notes=['口径说明：①贡献率与退款率为公司财务部2025-10发布的官方口径，按渠道统一适用；②净贡献=订单金额×(1-退款率)×贡献率；③跨渠道订单按下单渠道适用对应口径。'])
wb.save(os.path.join(ATT, '附件03_渠道经营口径表.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'CLV模型规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
    ['CLV-001', '数据范围', '全部100名注册客户，订单历史2024-11-01~2025-10-31，基准日2025-11-01；金额统一USD口径'],
    ['CLV-002', '有效订单/有效GMV', '订单状态=已退款的订单不计入有效GMV与净贡献合计，但计入订单数与活跃月数判定（客户行为真实发生）'],
    ['CLV-003', '净贡献额', '客户净贡献=Σ(有效订单金额×(1-渠道退款率)×渠道贡献率)，渠道口径见附件03；退款单净贡献按0计'],
    ['CLV-004', '活跃月数', '活跃月数=首单自然月~最近下单自然月（含首尾）的月数差+1，最小为1；按全部订单（含退款单）日期判定'],
    ['CLV-005', '活跃度分档', '最近下单距基准日≤30天=活跃；31~90天=休眠；>90天=流失（边界含当日：距今恰30天属活跃、恰31天属休眠）'],
    ['CLV-006', '预期剩余贡献月数T', '查表：活跃{1单:5,2单:9,3-4单:13,≥5单:17}；休眠{1:2,2:4,3-4:7,≥5:10}；流失{1:1,2:2,3-4:3,≥5:5}；订单数按有效订单数计'],
    ['CLV-007', 'CLV公式与价值分层', 'CLV=月均净贡献(净贡献额÷活跃月数)×T；价值分层建议：S级≥$600、A级$300~600、B级$100~300、C级<$100'],
    ['CLV-008', '口径边界', '新客（首单距基准日≤90天）同样适用本模型，但报告须标注"预测置信度低"；跨渠道客户按各订单下单渠道分别适用贡献率'],
]
w.style_sheet(ws, hdr, rules, [10, 22, 110],
    '棉朵BloomBaby · 客户生命周期价值核算 · 附件04 CLV模型规则（v1.0，2025-11-01生效）',
    notes=['说明：①本模型为公司CRM官方CLV v1.0口径，所有中间量可由附件02+03独立复算；②活跃度与T表联动：流失客户T值小是模型对沉默客户贡献衰减的保守处理；③CLV为未来贡献预测值，非历史已实现价值。'])
wb.save(os.path.join(ATT, '附件04_CLV模型规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 CLV明细
ws = wb.active; ws.title = '客户CLV明细'
hdr = ['排名', '客户ID', '注册渠道', '国家/站点', '有效订单数', '累计有效GMV(USD)', '累计净贡献(USD)',
       '活跃月数', '月均净贡献(USD)', '最近下单距基准天数', '活跃度', 'T(剩余月数)', 'CLV(USD)', 'CLV分层']
data = []
for i, r in enumerate(rows, 1):
    data.append([i, r['cid'], r['reg_ch'], r['site'], r['n_valid'], r['gmv'], r['nc'], r['months'],
                 r['mu'], r['days'], r['act'], r['T'], r['clv'], clv_tier(r['clv'])])
w.style_sheet(ws, hdr, data, [6, 10, 16, 10, 10, 15, 15, 9, 14, 16, 8, 11, 11, 12],
    '棉朵BloomBaby · 2025年11月客户CLV核算报告 · 客户CLV明细（基准日2025-11-01，按CLV降序）',
    notes=['口径说明：①有效订单数/有效GMV/净贡献按附件04 CLV-002~003口径；②CLV=月均净贡献×T，T按CLV-006表；③分层阈值见CLV-007；④金额USD。'])
# Sheet2 分层汇总
ws2 = wb.create_sheet('CLV分层汇总')
hdr2 = ['CLV分层', '客户数', '占比(%)', '分层CLV合计(USD)', '分层平均CLV(USD)']
data2 = [[t, tier_stats[t]['n'], tier_stats[t]['pct'], tier_stats[t]['sum_clv'], tier_stats[t]['avg_clv']]
         for t in tier_order]
data2.append(['合计', N, 100.0, total_clv, avg_clv])
w.style_sheet(ws2, hdr2, data2, [14, 8, 10, 18, 18],
    '棉朵BloomBaby · CLV价值分层汇总（分母=客户总数100）',
    notes=['口径说明：①分层阈值S≥$600/A$300~600/B$100~300/C<$100（CLV-007）；②占比分母=100名客户；③S/A级合计占总CLV的比例见渠道汇总页交叉分析。'])
# Sheet3 渠道汇总
ws3 = wb.create_sheet('渠道CLV汇总')
hdr3 = ['注册渠道', '客户数', '客户占比(%)', 'CLV合计(USD)', '平均CLV(USD)', '平均有效GMV(USD/人)']
data3 = []
for ch in sorted(ch_stats, key=lambda c: -ch_stats[c]['total_clv']):
    s = ch_stats[ch]
    data3.append([ch, s['n'], round(s['n']/N*100, 1), s['total_clv'], s['avg_clv'], s['avg_gmv']])
data3.append(['合计', N, 100.0, total_clv, avg_clv, round(total_gmv/N, 2)])
w.style_sheet(ws3, hdr3, data3, [16, 8, 10, 14, 12, 18],
    '棉朵BloomBaby · 分注册渠道CLV汇总（基准日2025-11-01）',
    notes=['口径说明：①按客户注册渠道统计（非下单渠道）；②客户占比分母=100；③独立站/线下门店客单高→平均CLV显著高于平台渠道，TikTok Shop US/天猫国际等低客单渠道平均CLV最低。'])
# Sheet4 活跃度与口径
ws4 = wb.create_sheet('活跃度与口径')
hdr4 = ['活跃度', '判定规则', '客户数', '占比(%)', '平均CLV(USD)', '说明']
act_rows = []
for act, label in [('活跃', '最近下单距基准日≤30天'), ('休眠', '31~90天'), ('流失', '>90天')]:
    grp = [r for r in rows if r['act'] == act]
    act_rows.append([act, label, len(grp), round(len(grp)/N*100, 1),
                     round(sum(r['clv'] for r in grp)/len(grp), 2) if grp else 0,
                     {'活跃': 'T值最高，预测贡献最大', '休眠': 'T值折减，需唤醒动作', '流失': 'T值最小，仅计边际贡献'}[act]])
w.style_sheet(ws4, hdr4, act_rows, [8, 30, 8, 10, 12, 40],
    '棉朵BloomBaby · 客户活跃度分布与CLV联动（基准日2025-11-01）',
    notes=['口径说明：①活跃度按CLV-005判定，边界含当日；②流失客户CLV不为零——模型对曾复购客户保留少量预测贡献（T≥1）；③新客（首单≤90天）CLV预测置信度低，已在明细页通过活跃月数=1可识别。'])
wb.save(os.path.join(DEL, '2025年11月客户CLV核算报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
print(' del:', os.listdir(DEL))
