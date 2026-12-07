#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056684166762280 评估体验问题影响 — NB-DB02渗漏事件影响评估
附件01 事件概况与数据窗口（口径M-001~010）
附件02 影响评估模型与阈值（分级S-01~/货币模型/汇率/价格源）
附件03 评论明细（NB-DB02 + 对照组NB-DB01/NB-Pull/FW-80）
附件04 工单明细（NB-DB02 SKU关联 + 渗漏标签全量）
附件05 订单销售明细（NB-DB02 + 对照组）
附件06 退货退款明细（NB-DB02 + 对照组）
产出 derived_d02.json。
"""
import os, sys, json, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import Workbook

TID = '7705056684166762280'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u = W.load_universe()
SKU = 'NB-DB02'
CTRL = ('NB-DB01', 'NB-Pull', 'FW-80')
LEAK_LABELS = {'漏尿', '渗漏', '闷湿', '纸尿裤漏', '红屁屁', '闷热'}
LEAK_KW = ['渗', '漏', '闷湿', '红屁屁']

def sheet(wb, name, title, headers, rows, notes=None):
    ws = wb.create_sheet(name)
    ws.append([title]); ws.append(headers)
    for r in rows:
        ws.append(r)
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    return ws

# ============ 数据子集 ============
nb_reviews = [r for r in u['reviews'] if r['SKU'] == SKU]
ctrl_reviews = [r for r in u['reviews'] if r['SKU'] in CTRL]
all_tk = W.all_ticket_export_rows(u['tickets'])
nb_tk = [r for r in all_tk if r['SKU'] == SKU]
leak_tk = [r for r in all_tk if str(r['问题分类_标签']).strip() in LEAK_LABELS]
nb_orders = [W.order_export_row(o) for o in u['orders'] if o['SKU'] == SKU]
ctrl_orders = [W.order_export_row(o) for o in u['orders'] if o['SKU'] in CTRL]
nb_returns = [W.return_export_row(r) for r in u['returns'] if r.get('SKU') == SKU]
ctrl_returns = [W.return_export_row(r) for r in u['returns'] if r.get('SKU') in CTRL]
print('counts:', len(nb_reviews), len(ctrl_reviews), len(nb_tk), len(leak_tk),
      len(nb_orders), len(ctrl_orders), len(nb_returns), len(ctrl_returns))

# ============ 附件03 评论明细 ============
RCOLS = ['评论ID', 'SKU', '商品名称', '品类', '渠道', '国家', '星级', '标题', '正文',
         '有用数', '日期', '已验证购买', '关联订单号']
wb = Workbook(write_only=True)
sheet(wb, 'NB-DB02评论', '棉朵BloomBaby · NB-DB02影响评估 · 附件03 商品评论明细（目标SKU+对照组）',
      RCOLS,
      [[r['评论ID'], r['SKU'], r['商品名称'], r['品类'], r['渠道'], r['国家'], r['星级'],
        r['标题'], r['正文'], r['有用数'], r['日期'], r['已验证购买'], r['关联订单号']]
       for r in sorted(nb_reviews, key=lambda r: r['评论ID'])],
      notes=['本表为NB-DB02全部评论（2025-09-01~11-15），星级为平台原始字段（1-5整数；非整数/越界为无效样本）。',
             '日期为评论发布日期；基线期/事件期划分见附件01（事件起点2025-10-18）。'])
sheet(wb, '对照组评论', '棉朵BloomBaby · 对照组评论明细（NB-DB01/NB-Pull/FW-80）',
      RCOLS,
      [[r['评论ID'], r['SKU'], r['商品名称'], r['品类'], r['渠道'], r['国家'], r['星级'],
        r['标题'], r['正文'], r['有用数'], r['日期'], r['已验证购买'], r['关联订单号']]
       for r in sorted(ctrl_reviews, key=lambda r: r['评论ID'])],
      notes=['对照组=同品类（消耗品）非事件SKU，用于反事实对比：剔除大盘/季节因素后识别NB-DB02特异性恶化。'])
wb.save(f'{OUT}/附件03_商品评论明细.xlsx')

# ============ 附件04 工单明细 ============
TCOLS = ['工单号', '渠道', '创建时间', '问题分类_标签', '问题描述', 'SKU', '商品品类',
         '优先级', '状态', '来源', '是否测试单', '是否垃圾邮件']
wb = Workbook(write_only=True)
sheet(wb, 'NB-DB02工单', '棉朵BloomBaby · NB-DB02影响评估 · 附件04 客服工单明细（SKU关联）',
      TCOLS, [[r[c] for c in TCOLS] for r in sorted(nb_tk, key=lambda r: r['工单号'])],
      notes=['本表为"SKU=NB-DB02"的全部工单（本地时间导出）；MercadoLibre渠道时间戳为墨西哥城时间(UTC-6)，其余为UTC，统计须换算UTC。',
             '是否测试单/是否垃圾邮件为导出标记，有效工单须剔除；窗口划分见附件01。'])
sheet(wb, '渗漏标签工单', '棉朵BloomBaby · 渗漏漏尿标签工单明细（全SKU）',
      TCOLS, [[r[c] for c in TCOLS] for r in sorted(leak_tk, key=lambda r: r['工单号'])],
      notes=['本表为"问题分类_标签"∈渗漏漏尿标签组（漏尿/渗漏/闷湿/纸尿裤漏/红屁屁/闷热）的全部工单，含各SKU，用于专项趋势与SKU占比分析。',
             '同上：本地时间导出、MELI时区UTC-6、有效性标记见字段。'])
wb.save(f'{OUT}/附件04_客服工单明细.xlsx')

# ============ 附件05 订单销售明细 ============
OCOLS = W.ORDER_EXPORT_COLS
wb = Workbook(write_only=True)
sheet(wb, 'NB-DB02订单', '棉朵BloomBaby · NB-DB02影响评估 · 附件05 订单销售明细（目标SKU+对照组）',
      OCOLS, [[r[c] for c in OCOLS] for r in sorted(nb_orders, key=lambda r: r['订单号'])],
      notes=['下单时间为UTC；MercadoLibre渠道实际时效以"天"记录（1天=24小时），其余以"小时"记录。',
             '履约状态∈{已妥投,运输中,已取消,签收异常}；币种见"币种"列；件数为订单件数。'])
sheet(wb, '对照组订单', '棉朵BloomBaby · 对照组订单明细（NB-DB01/NB-Pull/FW-80）',
      OCOLS, [[r[c] for c in OCOLS] for r in sorted(ctrl_orders, key=lambda r: r['订单号'])],
      notes=['对照组订单用于反事实：对比事件前后订单量/件数变化，剔除大促与季节因素。'])
wb.save(f'{OUT}/附件05_订单销售明细.xlsx')

# ============ 附件06 退货退款明细 ============
RC = W.RETURN_EXPORT_COLS
wb = Workbook(write_only=True)
sheet(wb, 'NB-DB02退货', '棉朵BloomBaby · NB-DB02影响评估 · 附件06 退货退款明细（目标SKU+对照组）',
      RC, [[r[c] for c in RC] for r in sorted(nb_returns, key=lambda r: r['退货单号'])],
      notes=['申请日期为退货/退款申请创建日期；类型∈{退货退款,换货,仅退款}；同一订单号可能多条记录，退货率按订单号去重。',
             '原因码含"渗漏漏尿"为事件直接证据；实际退款金额为原币，币种见"币种"列；状态∈{审核中,已完成,已拒绝}。'])
sheet(wb, '对照组退货', '棉朵BloomBaby · 对照组退货退款明细（NB-DB01/NB-Pull/FW-80）',
      RC, [[r[c] for c in RC] for r in sorted(ctrl_returns, key=lambda r: r['退货单号'])],
      notes=['对照组退货用于反事实：对比事件前后退货率/退款金额变化。'])
wb.save(f'{OUT}/附件06_退货退款明细.xlsx')

# ============ 指标计算 ============
BASE_W = (dt.date(2025, 9, 1), dt.date(2025, 10, 17))    # 基线期
EV_W = (dt.date(2025, 10, 18), dt.date(2025, 11, 15))     # 事件期
EV_EARLY = (dt.date(2025, 10, 18), dt.date(2025, 10, 31))
EV_LATE = (dt.date(2025, 11, 1), dt.date(2025, 11, 15))
FXC = {'USD': 1.0, 'EUR': 0.91, 'GBP': 1 / 1.27, 'MXN': 17.32, 'CNY': 7.10}

def p(d): return 'pre' if d < dt.date(2025, 10, 18) else 'post'
def p3(d):
    return 'pre' if d < dt.date(2025, 10, 18) else ('early' if d < dt.date(2025, 11, 1) else 'late')

def valid_star(r):
    try:
        s = int(str(r['星级']).strip())
        return 1 <= s <= 5
    except (ValueError, TypeError):
        return False

def review_stats(rows, t0, t1):
    sub = [r for r in rows if valid_star(r) and t0 <= dt.date.fromisoformat(r['日期']) <= t1]
    n = len(sub)
    if not n: return {'n': 0}
    neg3 = sum(1 for r in sub if r['星级'] <= 3)
    neg2 = sum(1 for r in sub if r['星级'] <= 2)
    leak = sum(1 for r in sub
               if any(k in (str(r['标题']) + str(r['正文'])) for k in LEAK_KW))
    return {'n': n, 'neg3': neg3, 'neg3_rate': neg3 / n, 'neg2': neg2,
            'neg2_rate': neg2 / n, 'avg': sum(r['星级'] for r in sub) / n,
            'leak_kw': leak}

def ticket_count(rows, t0, t1):
    n = 0
    for r in rows:
        if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
            continue
        d = W.local_to_utc(r['渠道'], r['创建时间'])
        if d and t0 <= d.date() <= t1:
            n += 1
    return n

def order_stats(rows, t0, t1):
    sub = [r for r in rows if W.pt(r['下单时间']) and t0 <= W.pt(r['下单时间']).date() <= t1]
    return {'n': len(sub), 'units': sum(r['件数'] for r in sub)}

def return_stats(rows, t0, t1):
    sub = [r for r in rows if W.pt(r['申请日期']) and t0 <= W.pt(r['申请日期']).date() <= t1]
    ret_orders = {r['订单号'] for r in sub if r['类型'] == '退货退款' and r['状态'] != '已拒绝'}
    swap_orders = {r['订单号'] for r in sub if r['类型'] == '换货' and r['状态'] != '已拒绝'}
    rf_orders = {r['订单号'] for r in sub if r['类型'] == '仅退款'}
    ret_units = sum(r['件数'] for r in sub
                    if r['类型'] == '退货退款' and r['状态'] != '已拒绝')
    leak_reason = sum(1 for r in sub if r.get('原因码') == '渗漏漏尿')
    cny = 0.0
    for r in sub:
        if r['状态'] == '已完成':
            try: amt = float(r['实际退款金额'] or 0)
            except (TypeError, ValueError): amt = 0.0
            cny += amt / FXC.get(r['币种'], 'USD') * 7.10
    return {'rows': len(sub), 'ret_orders': len(ret_orders), 'ret_units': ret_units,
            'swap_orders': len(swap_orders), 'rf_orders': len(rf_orders),
            'leak_reason': leak_reason, 'refund_cny': round(cny)}

def days(t0, t1): return (t1 - t0).days + 1

DAYS_PRE = days(*BASE_W); DAYS_EV = days(*EV_W)  # 47 / 29
derived = {'windows': {'base': BASE_W[0].isoformat() + '~' + BASE_W[1].isoformat(),
                       'event': EV_W[0].isoformat() + '~' + EV_W[1].isoformat(),
                       'days_pre': DAYS_PRE, 'days_ev': DAYS_EV},
           'nb': {}, 'ctrl': {}}
for tag, rows_rv, rows_tk, rows_od, rows_rt in [
        ('nb', nb_reviews, nb_tk, nb_orders, nb_returns),
        ('ctrl', ctrl_reviews, None, ctrl_orders, ctrl_returns)]:
    d = {'reviews': {}, 'tickets': {}, 'orders': {}, 'returns': {}}
    for pn, win in [('pre', BASE_W), ('post', EV_W), ('early', EV_EARLY), ('late', EV_LATE)]:
        d['reviews'][pn] = review_stats(rows_rv, *win)
    d['orders'] = {}
    for pn, win in [('pre', BASE_W), ('post', EV_W), ('early', EV_EARLY), ('late', EV_LATE)]:
        d['orders'][pn] = order_stats(rows_od, *win)
    d['returns'] = {}
    for pn, win in [('pre', BASE_W), ('post', EV_W), ('early', EV_EARLY), ('late', EV_LATE)]:
        d['returns'][pn] = return_stats(rows_rt, *win)
    derived[tag] = d
# NB 工单（SKU关联）与渗漏标签工单
for pn, win in [('pre', BASE_W), ('post', EV_W)]:
    derived['nb']['tickets'][pn] = ticket_count(nb_tk, *win)
    derived['leak_tk'] = derived.get('leak_tk', {})
    derived['leak_tk'][pn] = ticket_count(leak_tk, *win)
# 日度序列（评论差评数/订单量/退货申请）
import collections
daily = collections.defaultdict(lambda: {'rv_n': 0, 'rv_neg': 0, 'ord_n': 0, 'ord_u': 0, 'rt_n': 0})
for r in nb_reviews:
    if valid_star(r):
        dd = r['日期']
        daily[dd]['rv_n'] += 1
        if r['星级'] <= 3: daily[dd]['rv_neg'] += 1
for r in nb_orders:
    dd = W.pt(r['下单时间']).date().isoformat()
    daily[dd]['ord_n'] += 1; daily[dd]['ord_u'] += r['件数']
for r in nb_returns:
    daily[r['申请日期']]['rt_n'] += 1
derived['daily'] = {k: dict(v) for k, v in sorted(daily.items())}

with open(f'{BASE}/tmp/derived_d02.json', 'w') as f:
    json.dump(derived, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps({'nb_reviews': derived['nb']['reviews'],
                  'ctrl_reviews': derived['ctrl']['reviews'],
                  'nb_tickets': derived['nb']['tickets'], 'leak_tk': derived['leak_tk'],
                  'nb_orders': derived['nb']['orders'], 'ctrl_orders': derived['ctrl']['orders'],
                  'nb_returns': derived['nb']['returns'], 'ctrl_returns': derived['ctrl']['returns']},
                 ensure_ascii=False, indent=1, default=str))
print('done')
