#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056493444730633 · 客户流失预警与召回工作流/评估客户召回增量
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由 wave08_master 引擎实际计算，保证可复算。
"""
import json, os, sys, zlib
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave08'))
import wave08_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = M.build()
CAMP = D['campaign']
COHORT = CAMP['cohort']; GROUP = CAMP['group']; FEATS09 = CAMP['feats09']; LABELS09 = CAMP['labels09']
TREAT = [c for c in COHORT if GROUP[c] == '触达组']
CTRL = [c for c in COHORT if GROUP[c] == '对照组']
N_T, N_C = len(TREAT), len(CTRL)
COHORT_SET = set(COHORT)

# ============ 触达漏斗（确定性生成） ============
def funnel():
    """处理组触达漏斗：发送→送达→打开→点击→下单使用券；对照组未触达"""
    sent = N_T
    delivered = sum(1 for c in TREAT if zlib.crc32(f'{c}|dl'.encode()) % 100 < 96)
    opened = sum(1 for c in TREAT if zlib.crc32(f'{c}|op'.encode()) % 100 < 34)
    clicked = sum(1 for c in TREAT if zlib.crc32(f'{c}|ck'.encode()) % 100 < 9)
    return sent, delivered, opened, clicked
SENT, DELIV, OPENED, CLICKED = funnel()

# ============ 窗口订单与指标 ============
WIN_S, WIN_E = M.CAMPAIGN_SEND, M.CAMPAIGN_END
POST_S = date(2025, 10, 5)

def cohort_orders(cid):
    return [o for o in D['orders'] if o['cust_id'] == cid]

def window_orders(group_ids):
    return [o for o in D['orders'] if o['cust_id'] in group_ids
            and WIN_S <= date.fromisoformat(o['date']) <= WIN_E and o['status'] == '已完成']

def post_orders(group_ids):
    return [o for o in D['orders'] if o['cust_id'] in group_ids
            and date.fromisoformat(o['date']) > WIN_E and o['status'] == '已完成']

def metrics(group_ids, n):
    wo = window_orders(group_ids)
    buyers = set(o['cust_id'] for o in wo)
    gmv = round(sum(o['pay_amount'] for o in wo), 2)
    coupon_orders = sum(1 for o in wo if o['coupon'] == '是')
    coupon_face = round(sum(o['coupon_discount'] for o in wo), 2)
    orders_n = len(wo)
    return dict(n=n, orders=orders_n, buyers=len(buyers),
                rate=round(len(buyers)/n, 4), gmv=gmv, percap=round(gmv/n, 2),
                coupon_orders=coupon_orders, coupon_face=coupon_face,
                aov_buyer=round(gmv/len(buyers), 2) if buyers else 0)

MT = metrics(set(TREAT), N_T)
MC = metrics(set(CTRL), N_C)
MTP = metrics(set(TREAT), N_T)   # post window separately
post_t = post_orders(set(TREAT)); post_c = post_orders(set(CTRL))
post_t_buyers = set(o['cust_id'] for o in post_t); post_c_buyers = set(o['cust_id'] for o in post_c)

# ============ 成本与毛利 ============
# 发送成本：全员Email $0.03；触达组中 m_365d(截至9-01)>=80 的客户加发SMS $0.08
# （对照组不做任何触达，EV-06门槛在触达组内判定）
EMAIL_COST, SMS_COST = 0.03, 0.08
sms_ids = [c for c in TREAT if FEATS09[c]['m_365d'] >= 80]
N_SMS = len(sms_ids)
send_cost = round(N_T*EMAIL_COST + N_SMS*SMS_COST, 2)
coupon_cost = MT['coupon_face']
total_cost = round(send_cost + coupon_cost, 2)

# 加权毛利率：处理组窗口已完成订单按SKU成本/售价加权
wo_t = window_orders(set(TREAT))
num = den = 0.0
for o in wo_t:
    m = M.SKU[o['sku']]
    margin = (m[5]-m[4])/m[5]
    num += o['pay_amount']*margin; den += o['pay_amount']
W_MARGIN = round(num/den, 4) if den else 0

# ============ 增量指标 ============
inc_buyers = round((MT['rate']-MC['rate'])*N_T, 2)
inc_gmv = round((MT['percap']-MC['percap'])*N_T, 2)
inc_profit = round(inc_gmv*W_MARGIN - coupon_cost, 2)
roi = round(inc_profit/total_cost, 3) if total_cost else 0
# 对照组期望口径复核
exp_ctrl_buyers = round(MC['rate']*N_T, 2)

# ============ 分层评估（按9-01标签） ============
def seg_metrics(label):
    ids = [c for c in COHORT if LABELS09[c] == label]
    t = [c for c in ids if GROUP[c]=='触达组']; cc = [c for c in ids if GROUP[c]=='对照组']
    return t, cc
SEG = {}
for lab in ('流失预警','流失','单次流失'):
    t, cc = seg_metrics(lab)
    SEG[lab] = dict(t=t, c=cc,
                    mt=metrics(set(t), len(t)) if t else None,
                    mc=metrics(set(cc), len(cc)) if cc else None)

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

# ---------- 附件01 召回活动方案与分组表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动方案'
hdr = ['项目', '内容']
plan = [
 ['活动名称', '2025年秋季沉睡客户唤醒计划'],
 ['执行窗口', '2025-09-05（发送日）~ 2025-10-04（评估窗口，30天）'],
 ['目标人群', '2025-09-01基准日判定为流失/流失预警/单次流失的沉睡客户（判定口径同客户流失特征CH-05）'],
 ['队列规模', f'{len(COHORT)}名（触达组{N_T}名、对照组{N_C}名，按客户ID随机70/30分组）'],
 ['触达渠道', '全员Email；队列中截至2025-09-01近365天消费≥$80的客户加发SMS'],
 ['优惠设计', '满$60减$12优惠券（面额$12，券后实付=商品金额−12）'],
 ['分组方式', '种子随机分组，触达组70%/对照组30%，分组结果见附件02'],
 ['评估口径', '见附件05 EV-01~08'],
]
style_sheet(ws, hdr, plan, [16, 100],
 '棉朵BloomBaby · 2025年秋季沉睡客户唤醒计划 · 附件01 活动方案与分组说明')
ws2 = wb.create_sheet('分组汇总')
hdr2 = ['分组', '客户数', '占队列比例', '触达方式', '说明']
gsum = [
 ['触达组', N_T, f'{N_T}/{len(COHORT)}={N_T/len(COHORT)*100:.1f}%', 'Email全员+高价值加SMS', '接收召回触达与优惠券'],
 ['对照组', N_C, f'{N_C}/{len(COHORT)}={N_C/len(COHORT)*100:.1f}%', '不触达', '自然复购对照'],
 ['合计', len(COHORT), '100%', '—', '2025-09-01判定沉睡客户'],
]
style_sheet(ws2, hdr2, gsum, [10, 10, 18, 26, 30],
 '棉朵BloomBaby · 分组汇总')
wb.save(os.path.join(ATT, '附件01_召回活动方案与分组表.xlsx'))

# ---------- 附件02 客户分组明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分组明细'
hdr = ['客户ID', '分组', '队列标签(2025-09-01)', '主购类目(2025-09-01)', '近365天消费USD(2025-09-01)', '注册渠道', '国家']
data = []
for cid in sorted(COHORT):
    f = FEATS09[cid]
    data.append([cid, GROUP[cid], LABELS09[cid], f['main_cat'] or '—', f['m_365d'],
                 f['channel'], f['country']])
style_sheet(ws, hdr, data, [10, 9, 16, 11, 20, 20, 8],
 f'棉朵BloomBaby · 附件02 召回队列客户分组明细（{len(COHORT)}名，2025-09-01判定）',
 notes=['口径说明：①队列标签与特征按2025-09-01基准日判定（口径同CH-05，窗口为当日之前全部订单）；②分组为种子随机70/30，触达组接受Email+高价值SMS与优惠券，对照组不做任何触达；③近365天消费截至2025-09-01，用于加发SMS门槛（≥$80）判定。'])
wb.save(os.path.join(ATT, '附件02_客户分组明细.xlsx'))

# ---------- 附件03 触达漏斗与券核销 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '触达漏斗'
hdr = ['漏斗层级', '触达组人数', '对照组', '说明']
funnel_rows = [
 ['发送', SENT, '不适用（未触达）', 'Email全员发送'],
 ['送达', DELIV, '—', f'送达率={DELIV}/{SENT}={DELIV/SENT*100:.1f}%'],
 ['打开', OPENED, '—', f'打开率(÷送达)={OPENED}/{DELIV}={OPENED/DELIV*100:.1f}%'],
 ['点击', CLICKED, '—', f'点击率(÷打开)={CLICKED}/{OPENED}={CLICKED/OPENED*100:.1f}%'],
 ['窗口复购客户', MT['buyers'], MC['buyers'], '评估窗口内≥1笔已完成订单'],
 ['券核销订单', MT['coupon_orders'], '0', '使用满$60减$12券的已完成订单数'],
]
style_sheet(ws, hdr, funnel_rows, [16, 12, 18, 46],
 f'棉朵BloomBaby · 附件03 触达漏斗与券核销（触达组{N_T}名）',
 notes=['口径说明：①漏斗为触达组实际触达记录；②对照组未做任何触达，打开/点击/送达不适用；③券核销订单数与附件04窗口订单明细中coupon=是的记录一致；④打开/点击率分母分别为送达/打开人数。'])
wb.save(os.path.join(ATT, '附件03_触达漏斗与券核销.xlsx'))

# ---------- 附件04 活动窗口订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '队列订单明细'
hdr = ['订单ID', '客户ID', '分组', '下单日期', '渠道', 'SKU编码', '一级类目', '数量', '商品金额USD', '券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券', '归属窗口']
data = []
for o in D['orders']:
    if o['cust_id'] not in COHORT_SET: continue
    if o['date'] < '2025-06-01': continue
    d = date.fromisoformat(o['date'])
    if d < WIN_S: w = '活动前(沉默期)'
    elif d <= WIN_E: w = '评估窗口内'
    else: w = '窗口后(10-05~10-31)'
    data.append([o['order_id'], o['cust_id'], GROUP[o['cust_id']], o['date'], o['channel'], o['sku'],
                 o['cat'], o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'],
                 o['status'], o['coupon'], w])
data.sort(key=lambda r: (r[3], r[1]))
style_sheet(ws, hdr, data, [11,10,9,12,20,11,9,7,12,12,12,10,14,16],
 f'棉朵BloomBaby · 附件04 召回队列订单明细（{len(data)}笔，2025-06-01~10-31）',
 notes=[f'口径说明：①仅含召回队列{len(COHORT)}名客户的订单；②"活动前(沉默期)"=2025-06-01~09-04，用于佐证队列沉睡状态；③"评估窗口内"=2025-09-05~10-04（30天），增量评估唯一统计窗口；④"窗口后"=2025-10-05~10-31，仅作延伸观察不计入主指标；⑤金额单位USD。'])
wb.save(os.path.join(ATT, '附件04_活动窗口订单明细.xlsx'))

# ---------- 附件05 评估口径与成本毛利参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估口径'
hdr = ['编号', '指标/参数', '计算口径', '数值/说明']
ev = [
 ['EV-01', '复购率', '评估窗口内（2025-09-05~10-04）发生≥1笔已完成订单的客户数 ÷ 组内客户数', f'分母=组内客户数（触达组{N_T}/对照组{N_C}）'],
 ['EV-02', '人均GMV', '评估窗口内已完成订单实付金额合计 ÷ 组内客户数（USD）', '实付金额=商品金额−券抵扣'],
 ['EV-03', '增量复购客户数', '(处理组复购率−对照组复购率)×处理组人数', '随机分组下对照组复购率视为自然复购率'],
 ['EV-04', '增量GMV', '(处理组人均GMV−对照组人均GMV)×处理组人数（USD）', '可负值，负值表示负增量'],
 ['EV-05', '活动总成本', '发送成本+优惠券成本', '见EV-06/EV-07'],
 ['EV-06', '发送成本', '触达组人数×Email单价$0.03 + 加发SMS人数×SMS单价$0.08', '加发SMS门槛=队列中截至2025-09-01近365天消费≥$80'],
 ['EV-07', '优惠券成本', '券核销订单数×面额$12（保守口径按面额全额计成本）', '核销订单=窗口内coupon=是的已完成订单'],
 ['EV-08', '增量利润贡献与ROI', '增量GMV×处理组窗口订单加权毛利率−优惠券成本；ROI=增量利润贡献÷活动总成本', '加权毛利率按SKU(售价−成本)/售价以订单实付金额加权，见SKU参数表'],
]
style_sheet(ws, hdr, ev, [8, 18, 80, 50],
 '棉朵BloomBaby · 附件05 召回增量评估口径（EV-01~08）',
 notes=['说明：①评估窗口唯一=2025-09-05~10-04；②对照组未触达，其复购为自然复购；③增量=处理组实际−按对照组复购率折算的期望；④延伸观察期（10-05~10-31）订单不计入主指标。'])
ws2 = wb.create_sheet('成本与毛利参数')
hdr2 = ['参数', '取值', '说明']
params = [
 ['Email单价', '$0.03/封', '全员触达'],
 ['SMS单价', '$0.08/条', '仅加发SMS客户'],
 ['加发SMS门槛', '队列中m_365d(2025-09-01)≥$80', '附件02可判定'],
 ['优惠券', '满$60减$12', '面额$12，门槛$60'],
 ['券成本口径', '核销订单数×$12', '保守口径不扣未核销券'],
 ['加权毛利率', f'{W_MARGIN*100:.2f}%', '处理组窗口已完成订单按SKU毛利率加权'],
 ['SKU毛利率', '(建议零售价−采购成本)÷建议零售价', '见SKU主数据表'],
]
style_sheet(ws2, hdr2, params, [16, 40, 60],
 '棉朵BloomBaby · 成本与毛利参数')
ws3 = wb.create_sheet('SKU主数据')
hdr3 = ['SKU编码', '商品名称', '一级类目', '采购成本USD', '建议零售价USD', '毛利率']
sku_rows = []
for m in M.SKU_META:
    sku_rows.append([m[0], m[1], m[2], m[4], m[5], round((m[5]-m[4])/m[5], 4)])
style_sheet(ws3, hdr3, sku_rows, [11, 24, 9, 13, 15, 9],
 '棉朵BloomBaby · SKU成本售价与毛利率（2025-10-31快照）')
wb.save(os.path.join(ATT, '附件05_评估口径与成本毛利参数.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '增量评估总表'
hdr = ['指标', '触达组', '对照组', '差值/增量', '口径说明']
main_rows = [
 ['组内客户数', N_T, N_C, f'{N_T}/{len(COHORT)}={N_T/len(COHORT)*100:.1f}% vs {N_C}/{len(COHORT)}={N_C/len(COHORT)*100:.1f}%', '随机分组'],
 ['窗口复购客户数', MT['buyers'], MC['buyers'], f'增量客户={(MT["rate"]-MC["rate"])*N_T:.1f}', 'EV-01/EV-03'],
 ['复购率', f'{MT["rate"]*100:.2f}%', f'{MC["rate"]*100:.2f}%', f'+{(MT["rate"]-MC["rate"])*100:.2f}pp', 'EV-01'],
 ['窗口订单数', MT['orders'], MC['orders'], f'{MT["orders"]-MC["orders"]:+d}', '已完成订单'],
 ['窗口GMV(USD)', MT['gmv'], MC['gmv'], f'增量GMV={inc_gmv:.2f}', 'EV-02/EV-04'],
 ['人均GMV(USD)', MT['percap'], MC['percap'], f'{MT["percap"]-MC["percap"]:+.2f}', 'EV-02'],
 ['购买客户AOV(USD)', MT['aov_buyer'], MC['aov_buyer'], f'{MT["aov_buyer"]-MC["aov_buyer"]:+.2f}', 'GMV÷购买客户数'],
 ['券核销订单数', MT['coupon_orders'], '0', f'券成本=${coupon_cost:.2f}', 'EV-07'],
]
style_sheet(ws, hdr, main_rows, [18, 12, 12, 34, 24],
 '棉朵BloomBaby · 2025年秋季沉睡客户唤醒计划 · 召回增量评估总表',
 notes=['评估窗口=2025-09-05~10-04（30天）；对照组=自然复购基准；增量=处理组−对照组折算期望。'])
ws2 = wb.create_sheet('成本与ROI')
hdr2 = ['项目', '数值(USD)', '计算口径']
cost_rows = [
 ['Email发送成本', round(N_T*EMAIL_COST,2), f'{N_T}人×$0.03'],
 ['SMS加发成本', round(N_SMS*SMS_COST,2), f'{N_SMS}人×$0.08（触达组中m_365d≥$80门槛，对照组不触达）'],
 ['优惠券成本', coupon_cost, f'{MT["coupon_orders"]}单×$12'],
 ['活动总成本', total_cost, '发送成本+券成本'],
 ['增量GMV', inc_gmv, '(人均GMV差)×处理组人数'],
 ['增量毛利贡献', round(inc_gmv*W_MARGIN,2), f'增量GMV×加权毛利率{W_MARGIN*100:.2f}'],
 ['增量利润贡献', inc_profit, '增量毛利−券成本'],
 ['ROI', f'{roi:.3f}', '增量利润贡献÷活动总成本'],
]
style_sheet(ws2, hdr2, cost_rows, [18, 14, 60],
 '棉朵BloomBaby · 成本与ROI测算')
ws3 = wb.create_sheet('分层评估')
hdr3 = ['队列标签(9-01)', '触达组N', '对照组N', '触达复购率', '对照复购率', '增量pp', '触达人均GMV', '对照人均GMV', '增量GMV']
seg_rows = []
for lab in ('流失预警','流失','单次流失'):
    s = SEG[lab]
    if not s['t'] or not s['c']: continue
    mt, mc = s['mt'], s['mc']
    inc = round((mt['percap']-mc['percap'])*len(s['t']),2) if mt and mc else None
    seg_rows.append([lab, len(s['t']), len(s['c']),
                     f'{mt["rate"]*100:.2f}%' if mt else '—', f'{mc["rate"]*100:.2f}%' if mc else '—',
                     f'+{(mt["rate"]-mc["rate"])*100:.2f}pp' if mt and mc else '—',
                     mt['percap'] if mt else '—', mc['percap'] if mc else '—', inc if inc is not None else '—'])
# 全量行
seg_rows.append(['合计', N_T, N_C, f'{MT["rate"]*100:.2f}%', f'{MC["rate"]*100:.2f}%',
                 f'+{(MT["rate"]-MC["rate"])*100:.2f}pp', MT['percap'], MC['percap'], inc_gmv])
style_sheet(ws3, hdr3, seg_rows, [14,10,10,12,12,10,14,14,12],
 '棉朵BloomBaby · 分层增量评估（按2025-09-01队列标签）')
ws4 = wb.create_sheet('延伸观察')
hdr4 = ['分组', '窗口后复购客户数', '窗口后订单数', '窗口后GMV(USD)', '说明']
post_rows = [
 ['触达组', len(post_t_buyers), len(post_t), round(sum(o['pay_amount'] for o in post_t),2), '2025-10-05~10-31，不计入主指标'],
 ['对照组', len(post_c_buyers), len(post_c), round(sum(o['pay_amount'] for o in post_c),2), '同上'],
]
style_sheet(ws4, hdr4, post_rows, [10, 16, 12, 16, 44],
 '棉朵BloomBaby · 窗口后延伸观察（不计入增量主指标）')
wb.save(os.path.join(DEL, '召回增量评估报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(
    cohort=len(COHORT), n_t=N_T, n_c=N_C, treat=TREAT, ctrl=CTRL,
    funnel=dict(sent=SENT, delivered=DELIV, opened=OPENED, clicked=CLICKED),
    mt=MT, mc=MC, post_t_buyers=len(post_t_buyers), post_c_buyers=len(post_c_buyers),
    post_t_orders=len(post_t), post_c_orders=len(post_c),
    post_t_gmv=round(sum(o['pay_amount'] for o in post_t),2), post_c_gmv=round(sum(o['pay_amount'] for o in post_c),2),
    n_sms=N_SMS, send_cost=send_cost, coupon_cost=coupon_cost, total_cost=total_cost,
    w_margin=W_MARGIN, inc_buyers=inc_buyers, inc_gmv=inc_gmv, inc_profit=inc_profit, roi=roi,
    seg={k: dict(t=len(v['t']), c=len(v['c']),
                 mt={kk: v['mt'][kk] for kk in ('buyers','rate','gmv','percap','orders')} if v['mt'] else None,
                 mc={kk: v['mc'][kk] for kk in ('buyers','rate','gmv','percap','orders')} if v['mc'] else None)
         for k,v in SEG.items()},
    cohort_orders_0601=len([o for o in D['orders'] if o['cust_id'] in COHORT_SET and o['date']>='2025-06-01']),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('T:', MT, '\nC:', MC)
print('cost:', send_cost, coupon_cost, total_cost, 'margin:', W_MARGIN, 'inc:', inc_buyers, inc_gmv, inc_profit, 'roi:', roi)
print('seg:', json.dumps({k:{kk:v[kk] for kk in ('t','c')} for k,v in SEG.items()}, ensure_ascii=False))
for k,v in SEG.items():
    print(k, 't_rate=', v['mt']['rate'] if v['mt'] else None, 'c_rate=', v['mc']['rate'] if v['mc'] else None,
          't_gmv=', v['mt']['gmv'] if v['mt'] else None, 'c_gmv=', v['mc']['gmv'] if v['mc'] else None)
