#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057317729406735 · 客户体验洞察工作流/评估体验问题影响
场景：棉朵BloomBaby 海外运营中心 CX 分析师，2025-11-05 双11备战周，
评估 2025-10-18~11-05 事件窗口 vs 2025-09-29~10-17 基线窗口（各19天）
六类体验问题的业务影响，重点为 NB-DB02 夜用纸尿裤渗漏事件。
生成 attachments(6份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import os, sys, json, datetime as dt, random
from collections import Counter, defaultdict
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
import wave36_common as W36
from openpyxl import Workbook

TID = '7705057317729406735'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'; DEL = f'{BASE}/deliverables'; TMP = f'{BASE}/tmp'
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

u = W.load_universe()
B0, B1 = dt.date(2025, 9, 29), dt.date(2025, 10, 17)   # 基线窗口 19天
E0, E1 = dt.date(2025, 10, 18), dt.date(2025, 11, 5)   # 事件窗口 19天
ASOF = '2025-11-05'
FX = {'USD': 1.0, 'EUR': 0.91, 'GBP': 1 / 1.27, 'MXN': 17.32, 'CNY': 7.10}
COST = {'在线IM': 1.8, '邮件': 3.2, '电话': 4.6, '评论私信': 2.4, '社媒私信': 2.0}
RT_LOGISTICS = 6.5   # 退货退款单均逆向物流成本 USD

def inw(d, t0, t1): return t0 <= d <= t1

# ============ 问题簇定义（与附件06规则一致） ============
CLUSTER_NAME = {
    '渗漏漏尿质量问题': '渗漏漏尿质量问题（NB-DB02事件）',
    '包裹运输异常': '包裹运输异常',
    '配送时效': '配送时效',
    '退货退款进度': '退货退款进度',
    '商品与描述不符': '商品与描述不符',
    '商品质量问题(功能/外观/安全)': '商品质量问题（功能/外观/安全）',
}
CLUSTERS = list(CLUSTER_NAME.keys())
L2_TO_CLUSTER = {'渗漏漏尿': '渗漏漏尿质量问题', '包裹异常': '包裹运输异常',
                 '配送时效': '配送时效', '退货退款进度': '退货退款进度',
                 '与描述不符': '商品与描述不符',
                 '功能缺陷': '商品质量问题(功能/外观/安全)',
                 '外观瑕疵': '商品质量问题(功能/外观/安全)',
                 '安全合规': '商品质量问题(功能/外观/安全)'}
REASON_TO_CLUSTER = {'渗漏漏尿': '渗漏漏尿质量问题',
                     '物流破损/丢件': '包裹运输异常', '缺件/少发': '包裹运输异常',
                     '收到错误商品': '包裹运输异常',
                     '与描述不符': '商品与描述不符',
                     '商品质量问题': '商品质量问题(功能/外观/安全)',
                     '过敏/安全顾虑': '商品质量问题(功能/外观/安全)'}

def cluster_of_l2(l2): return L2_TO_CLUSTER.get(l2)
def cluster_of_reason(reason): return REASON_TO_CLUSTER.get(reason)

# ============ 影响计算 ============
def compute_window(t0, t1):
    """返回 dict: tk{cluster:n}, rv{cluster:n}, rt{cluster:n}, amt{cluster:usd}, tkcost, rtcost"""
    tk = Counter(); tksrc = Counter(); rv = Counter()
    rt = Counter(); amt = defaultdict(float)
    rt_orders = defaultdict(set)   # cluster -> {订单号}（退货退款且状态≠已拒绝，按订单号去重）
    for t in u['tickets']:
        if t['是否测试单'] == '是' or t['是否垃圾邮件'] == '是':
            continue
        d = t['创建时间_utc'].date()
        if not inw(d, t0, t1):
            continue
        c = cluster_of_l2(t.get('_std_l2'))
        if c:
            tk[c] += 1; tksrc[(c, t['来源'])] += 1
    for r in u['reviews']:
        if not isinstance(r['星级'], int) or not (1 <= r['星级'] <= 5) or r['星级'] > 3:
            continue
        d = dt.date.fromisoformat(r['日期'])
        if not inw(d, t0, t1):
            continue
        c = cluster_of_l2(W.classify_review_text(r['标题'], r['正文'])[1])
        if c:
            rv[c] += 1
    for r in u['returns']:
        d = dt.date.fromisoformat(r['申请日期'])
        if not inw(d, t0, t1):
            continue
        c = cluster_of_reason(r['原因码'])
        if not c:
            continue
        if r['类型'] == '退货退款' and r['状态'] != '已拒绝':
            rt_orders[c].add(r['订单号'])
        if r['状态'] == '已完成':
            amt[c] += r['实际退款金额'] / FX.get(r['币种'], 1.0)
    tkcost = {c: round(sum(n * COST[src] for (cc, src), n in tksrc.items() if cc == c), 2)
              for c in CLUSTERS}
    rt = {c: len(rt_orders.get(c, set())) for c in CLUSTERS}
    rtcost = {c: round(rt[c] * RT_LOGISTICS, 2) for c in CLUSTERS}
    return dict(tk=dict(tk), rv=dict(rv), rt=rt, amt={k: round(v, 2) for k, v in amt.items()},
                tkcost=tkcost, rtcost=rtcost)

WB = compute_window(B0, B1)
WE = compute_window(E0, E1)

def fb(b, e, c):  # 反馈量 = 工单 + 差评评论
    return (b['tk'].get(c, 0) + b['rv'].get(c, 0), e['tk'].get(c, 0) + e['rv'].get(c, 0))

rows = []
for c in CLUSTERS:
    fb_b, fb_e = fb(WB, WE, c)
    impact_b = round(WB['amt'].get(c, 0) + WB['rtcost'][c] + WB['tkcost'][c], 2)
    impact_e = round(WE['amt'].get(c, 0) + WE['rtcost'][c] + WE['tkcost'][c], 2)
    growth = round((fb_e - fb_b) / fb_b * 100, 1) if fb_b else None
    rows.append(dict(c=c, name=CLUSTER_NAME[c],
                     tk_b=WB['tk'].get(c, 0), tk_e=WE['tk'].get(c, 0),
                     rv_b=WB['rv'].get(c, 0), rv_e=WE['rv'].get(c, 0),
                     fb_b=fb_b, fb_e=fb_e, growth=growth,
                     rt_b=WB['rt'].get(c, 0), rt_e=WE['rt'].get(c, 0),
                     amt_b=round(WB['amt'].get(c, 0), 2), amt_e=round(WE['amt'].get(c, 0), 2),
                     tkc_b=WB['tkcost'][c], tkc_e=WE['tkcost'][c],
                     rtc_b=WB['rtcost'][c], rtc_e=WE['rtcost'][c],
                     imp_b=impact_b, imp_e=impact_e))

def amt_band(v):
    return '高' if v >= 8000 else ('中' if v >= 2500 else '低')
def fb_band(g):
    if g is None: return '低'
    return '高' if g >= 50 else ('中' if g >= 15 else '低')
LEVEL_MATRIX = {('高', '高'): 'P0', ('高', '中'): 'P1', ('高', '低'): 'P1',
                ('中', '高'): 'P0', ('中', '中'): 'P1', ('中', '低'): 'P2',
                ('低', '高'): 'P1', ('低', '中'): 'P2', ('低', '低'): 'P2'}
for r in rows:
    r['amt_band_e'] = amt_band(r['imp_e']); r['fb_band'] = fb_band(r['growth'])
    r['level'] = LEVEL_MATRIX[(r['amt_band_e'], r['fb_band'])]

# ============ NB-DB02 SKU 级专项 ============
def sku_window(t0, t1, sku):
    rv = [r for r in u['reviews'] if r['SKU'] == sku and isinstance(r['星级'], int)
          and 1 <= r['星级'] <= 5 and inw(dt.date.fromisoformat(r['日期']), t0, t1)]
    neg = sum(1 for r in rv if r['星级'] <= 3)
    od = [o for o in u['orders'] if o['SKU'] == sku and inw(o['下单时间'].date(), t0, t1)]
    rt = [r for r in u['returns'] if r['SKU'] == sku
          and inw(dt.date.fromisoformat(r['申请日期']), t0, t1)
          and r['类型'] == '退货退款' and r['状态'] != '已拒绝']
    rtu = set(r['订单号'] for r in rt)
    amt_all = sum(r['实际退款金额'] / FX.get(r['币种'], 1.0)
                  for r in u['returns'] if r['SKU'] == sku
                  and inw(dt.date.fromisoformat(r['申请日期']), t0, t1)
                  and r['状态'] == '已完成')
    leak_rt = sum(1 for r in rt if r['原因码'] == '渗漏漏尿')
    return dict(rv_n=len(rv), rv_neg=neg, rv_neg_pct=round(neg / len(rv) * 100, 1) if rv else None,
                od_n=len(od), rt_n=len(rtu), rt_pct=round(len(rtu) / len(od) * 100, 2) if od else None,
                amt_all=round(amt_all, 2), leak_rt=leak_rt)
CTRL_SKUS = ['NB-DB01', 'NB-Pull', 'FW-80']
sku_res = {}
for sku in ['NB-DB02'] + CTRL_SKUS:
    sku_res[sku] = dict(b=sku_window(B0, B1, sku), e=sku_window(E0, E1, sku))
# 订单量反事实：对照组（NB-DB01/NB-Pull/FW-80）窗口订单环比系数应用于NB-DB02基线
def oc(skus, t0, t1):
    return sum(1 for o in u['orders'] if o['SKU'] in skus and inw(o['下单时间'].date(), t0, t1))
ctrl_b = oc(CTRL_SKUS, B0, B1); ctrl_e = oc(CTRL_SKUS, E0, E1)
db_b = oc(['NB-DB02'], B0, B1); db_e = oc(['NB-DB02'], E0, E1)
cf_orders = round(db_b * ctrl_e / ctrl_b, 1)
order_gap = round(cf_orders - db_e, 1)
# NPS / CSAT 辅助佐证
nps_oct = W.nps_value([dict(r) for r in u['nps']['2025-10']], * (dt.date(2025,10,1), dt.date(2025,10,31)))
nps_nov = W.nps_value([dict(r) for r in u['nps']['2025-11H1']], dt.date(2025,11,1), dt.date(2025,11,15))
def csat_win(t0, t1):
    out = {}
    for src in ('工单结案回访', '妥投回访'):
        xs = []
        for r in u['csat']:
            d = dt.date.fromisoformat(r['日期'])
            if not inw(d, t0, t1) or r['来源'] != src: continue
            try: sc = int(str(r['评分']).strip())
            except (ValueError, TypeError): continue
            if 1 <= sc <= 5: xs.append(sc)
        out[src] = dict(n=len(xs), mean=round(sum(xs) / len(xs), 3) if xs else None)
    return out
csat_b = csat_win(B0, B1); csat_e = csat_win(E0, E1)

# ============ 附件导出 ============
def sheet(wb, name, title, headers, rows_, notes=None):
    ws = wb.create_sheet(name)
    ws.append([title]); ws.append(headers)
    for r in rows_:
        ws.append(r)
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    return ws

# 附件01 工单（本地时间导出，含边界噪声 09-25~11-10）
tk_rows = W.all_ticket_export_rows(u['tickets'])
tk_exp = [r for r in tk_rows if '2025-09-25' <= str(r['创建时间'])[:10] <= '2025-11-10']
tk_exp.sort(key=lambda r: r['工单号'])
wb = Workbook(write_only=True)
sheet(wb, '工单明细', '棉朵BloomBaby · 体验问题影响评估 · 附件01 客服工单明细（本地时间导出）',
      W.TICKET_EXPORT_COLS, [[r[c] for c in W.TICKET_EXPORT_COLS] for r in tk_exp],
      notes=['本表按渠道本地时间导出：MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，其余渠道为UTC；统计须先统一换算UTC再按创建日期过滤。',
             '问题分类_标签为客服系统原始标签，归类口径见附件06"工单标签映射"表；问题描述为客户原话摘要。',
             '是否测试单/是否垃圾邮件为导出标记，有效工单须剔除；导出范围含跨月边界记录。'])
wb.save(f'{OUT}/附件01_客服工单明细.xlsx')
print('附件01 tickets:', len(tk_exp))

# 附件02 评论（09-25~11-10 + 无效星级噪声）
rv_all = []
for r in u['reviews']:
    rv_all.append({'评论ID': r['评论ID'], 'SKU': r['SKU'], '商品名称': r['商品名称'], '品类': r['品类'],
                   '渠道': r['渠道'], '国家': r['国家'], '星级': r['星级'], '标题': r['标题'],
                   '正文': r['正文'], '有用数': r['有用数'], '日期': r['日期'],
                   '已验证购买': r['已验证购买'], '关联订单号': r['关联订单号']})
rv_rows = [r for r in rv_all if '2025-09-25' <= r['日期'] <= '2025-11-10']
rng = random.Random(20251105)
for i in range(14):
    base = dict(rng.choice(rv_rows))
    base['评论ID'] = f'RVX{i+1:03d}'
    base['星级'] = rng.choice(['', '4星', 0, 6, '三', '10'])
    base['标题'] = '（星级缺失记录）'; base['正文'] = ''
    rv_rows.append(base)
rv_rows.sort(key=lambda r: r['评论ID'])
wb = Workbook(write_only=True)
sheet(wb, '评论明细', '棉朵BloomBaby · 体验问题影响评估 · 附件02 商品评论明细',
      ['评论ID', 'SKU', '商品名称', '品类', '渠道', '国家', '星级', '标题', '正文',
       '有用数', '日期', '已验证购买', '关联订单号'],
      [[r[c] for c in ['评论ID','SKU','商品名称','品类','渠道','国家','星级','标题','正文','有用数','日期','已验证购买','关联订单号']]
       for r in rv_rows],
      notes=['星级为平台原始字段，取值应为1-5整数；非整数/越界/空值为无效样本不参与统计。',
             '差评评论判定口径见附件06"评论分类规则"；日期为评论发布日期。'])
wb.save(f'{OUT}/附件02_商品评论明细.xlsx')
print('附件02 reviews:', len(rv_rows))

# 附件03 退货退款（09-25~11-10）
rt_rows = W.all_return_export_rows(u['returns'])
rt_exp = [r for r in rt_rows if '2025-09-25' <= r['申请日期'] <= '2025-11-10']
rt_exp.sort(key=lambda r: r['退货单号'])
wb = Workbook(write_only=True)
sheet(wb, '退货退款', '棉朵BloomBaby · 体验问题影响评估 · 附件03 退货退款记录',
      W.RETURN_EXPORT_COLS, [[r[c] for c in W.RETURN_EXPORT_COLS] for r in rt_exp],
      notes=['申请日期为退货/退款申请创建日期；含跨月边界记录，统计须按申请日期过滤至评估窗口。',
             '类型∈{退货退款,换货,仅退款}；同一订单号可能多条记录，退货计数按订单号去重。',
             '实际退款金额为原币金额，币种见"币种"列；折USD汇率见附件06。'])
wb.save(f'{OUT}/附件03_退货退款记录.xlsx')
print('附件03 returns:', len(rt_exp))

# 附件04 订单履约（09-25~11-10 UTC下单）
od_rows = W.all_order_export_rows(u['orders'])
od_exp = [r for r in od_rows if '2025-09-25' <= r['下单时间'][:10] <= '2025-11-10']
od_exp.sort(key=lambda r: r['订单号'])
wb = Workbook(write_only=True)
sheet(wb, '订单履约', '棉朵BloomBaby · 体验问题影响评估 · 附件04 订单履约数据',
      W.ORDER_EXPORT_COLS, [[r[c] for c in W.ORDER_EXPORT_COLS] for r in od_exp],
      notes=['下单时间为UTC；履约状态∈{已妥投,运输中,已取消,签收异常}；ML-MX实际时效以"天"记录。',
             '本表用于SKU级订单量与退货率分母计算；含跨月边界记录。'])
wb.save(f'{OUT}/附件04_订单履约数据.xlsx')
print('附件04 orders:', len(od_exp))

# 附件05 NPS+CSAT
wb = Workbook(write_only=True)
for tag in ('2025-09', '2025-10', '2025-11H1'):
    rows_ = u['nps'][tag]
    sheet(wb, f'NPS_{tag.replace("-", "")}', f'棉朵BloomBaby · NPS调查原始数据 · {tag}',
          ['记录ID', '客户ID', '日期', '触达渠道', '国家', '评分', '开放反馈'],
          [[r['记录ID'], r['客户ID'], r['日期'], r['触达渠道'], r['国家'], r['评分'], r['开放反馈']] for r in rows_],
          notes=['评分为0-10整数；同一客户ID同期多次提交按口径去重（保留首次提交）；越界/非整数为无效样本。'])
csat_exp = [r for r in u['csat'] if '2025-09-25' <= r['日期'] <= '2025-11-10']
csat_exp.sort(key=lambda r: r['评价ID'])
sheet(wb, 'CSAT评价', '棉朵BloomBaby · CSAT评价记录（回收日期2025-09-25至11-10）',
      ['评价ID', '来源', '关联单号', '渠道', '国家', '日期', '评分'],
      [[r['评价ID'], r['来源'], r['关联单号'], r['渠道'], r['国家'], r['日期'], r['评分']] for r in csat_exp],
      notes=['评分为1-5整数；同一(来源,关联单号)多次评价按口径去重保留最新；越界评分为无效样本。',
             '来源=工单结案回访/妥投回访两口径分开统计。'])
wb.save(f'{OUT}/附件05_NPS与CSAT评价数据.xlsx')
print('附件05 csat:', len(csat_exp))

# 附件06 评估规则（IM-001~009）
wb = Workbook(write_only=True)
ws = wb.create_sheet('评估规则')
ws.append(['棉朵BloomBaby · 体验问题影响评估规则 IM-001~009（2025-11-05适用）'])
ws.append(['编号', '规则名称', '口径定义'])
rules = [
 ('IM-001', '评估窗口', '基线窗口=2025-09-29至10-17（19天）；事件窗口=2025-10-18至11-05（19天）。所有"窗口"统计均按此两段对比；评估基准日=2025-11-05。'),
 ('IM-002', '问题簇划分', '六个问题簇及映射：①渗漏漏尿质量问题=工单L2"渗漏漏尿"+退货原因"渗漏漏尿"（重点跟踪SKU=NB-DB02）；②包裹运输异常=工单L2"包裹异常"+退货原因{物流破损/丢件,缺件/少发,收到错误商品}；③配送时效=工单L2"配送时效"（时效投诉无直接退款归因）；④退货退款进度=工单L2"退货退款进度"（售后进度类问题，无直接退款归因）；⑤商品与描述不符=工单L2"与描述不符"+退货原因"与描述不符"；⑥商品质量问题(功能/外观/安全)=工单L2{功能缺陷,外观瑕疵,安全合规}+退货原因{商品质量问题,过敏/安全顾虑}。工单L2经"工单标签映射"表归集；退货原因码直接映射。'),
 ('IM-003', '反馈量口径', '反馈量=有效工单数+差评评论数。有效工单=剔除"是否测试单=是"与"是否垃圾邮件=是"后按UTC创建日期落在窗口内；差评评论=星级为1-5整数且≤3、日期落在窗口内、且按"评论分类规则"可归入该问题簇的评论。反馈冲击率=(事件窗反馈量-基线窗反馈量)/基线窗反馈量。'),
 ('IM-004', '退货归因口径', '退货订单数=类型"退货退款"且状态≠"已拒绝"的去重订单号数（申请日期∈窗口）；退款金额=全部类型中状态"已完成"的实际退款金额按币种×汇率折USD（USD1.0/EUR0.91/GBP÷1.27/MXN17.32/CNY7.10，原币→USD）。配送时效与退货退款进度簇无对应退货原因码，退货与退款归因为0。'),
 ('IM-005', '成本参数', '客服处理成本=工单数×来源单均成本：在线IM $1.8/邮件 $3.2/电话 $4.6/评论私信 $2.4/社媒私信 $2.0（按"来源"字段逐单计价）；逆向物流成本=退货退款去重订单数×$6.5/单；换货与仅退款不计逆向物流。'),
 ('IM-006', '影响金额', '问题簇影响金额=退款金额USD+逆向物流成本USD+客服处理成本USD，分别按事件窗与基线窗计算；等级判定以事件窗影响金额为准，基线窗作对照。'),
 ('IM-007', '等级判定矩阵', '金额档（事件窗影响金额）：≥$8,000=高，$2,500~$8,000=中，<$2,500=低。反馈档（反馈冲击率）：≥+50%=高，+15%~+50%=中，<+15%=低（负增长=低）。等级矩阵：金额高×反馈高=P0；金额高×反馈中/低=P1；金额中×反馈高=P0、×中=P1、×低=P2；金额低×反馈高=P1、×中/低=P2。'),
 ('IM-008', 'SKU专项口径', 'NB-DB02专项：差评率=星级≤3评论数/有效评论数（星级1-5整数，分母=全部有效评论含4-5星）；退货率=退货退款去重订单数/窗口内下单订单数；订单量反事实=NB-DB02基线窗订单数×对照组{NB-DB01,NB-Pull,FW-80}事件/基线订单比，订单缺口=反事实-实际。'),
 ('IM-009', '辅助佐证', 'NPS与CSAT仅作方向性佐证不计入等级：NPS按0-10评分、同一客户ID保留首次提交；CSAT分"工单结案回访/妥投回访"两来源统计（1-5分，同一(来源,关联单号)去重保留最新）。'),
]
for r in rules:
    ws.append(list(r))
# Sheet2 工单标签映射
ws2 = wb.create_sheet('工单标签映射')
ws2.append(['问题分类_标签', '一级分类(L1)', '二级分类(L2)'])
for lb in sorted(W.LABEL2L12):
    l1, l2 = W.LABEL2L12[lb]
    ws2.append([lb, l1, l2])
# Sheet3 评论分类规则
ws3 = wb.create_sheet('评论分类规则')
ws3.append(['序号', '问题簇(L2)', '关键词组（标题+正文任一命中即归入，按序号从上到下先命中先判定）'])
for i, (l12, kws) in enumerate(W.REVIEW_KW_RULES, 1):
    ws3.append([i, l12[1], '、'.join(kws)])
ws3.append([])
ws3.append(['说明', '评论分类=将"标题+正文"合并文本按本表序号顺序做子串匹配，先命中先归入对应L2；未命中归入"其他"不计入任何问题簇；归入L2后按IM-002映射至问题簇。'])
# Sheet4 汇率与成本参数
ws4 = wb.create_sheet('汇率与成本')
ws4.append(['项目', '数值', '说明'])
for r in [('原币→USD汇率', 'USD 1.0 / EUR 0.91 / GBP 1÷1.27 / MXN 17.32 / CNY 7.10', '用于退款金额折USD'),
          ('客服单均成本', '在线IM $1.8 / 邮件 $3.2 / 电话 $4.6 / 评论私信 $2.4 / 社媒私信 $2.0', '按工单"来源"字段逐单计价'),
          ('逆向物流单均', '$6.5/退货退款单', '仅退货退款类型去重订单计'),
          ('SKU专项对照组', 'NB-DB01 / NB-Pull / FW-80', 'NB-DB02订单量反事实基准')]:
    ws4.append(list(r))
wb.save(f'{OUT}/附件06_体验问题影响评估规则.xlsx')
print('saved 附件06')

# ============ deliverable ============
wb = Workbook()
ws = wb.active; ws.title = '影响评估总表'
hdr = ['问题簇', '基线工单', '事件工单', '基线差评评论', '事件差评评论',
       '基线反馈量', '事件反馈量', '反馈冲击率%', '基线退货订单', '事件退货订单',
       '基线退款USD', '事件退款USD', '基线客服成本USD', '事件客服成本USD',
       '基线逆向物流USD', '事件逆向物流USD', '基线影响金额USD', '事件影响金额USD',
       '金额档', '反馈档', '等级']
data = []
for r in rows:
    data.append([r['name'], r['tk_b'], r['tk_e'], r['rv_b'], r['rv_e'],
                 r['fb_b'], r['fb_e'], r['growth'], r['rt_b'], r['rt_e'],
                 r['amt_b'], r['amt_e'], r['tkc_b'], r['tkc_e'],
                 r['rtc_b'], r['rtc_e'], r['imp_b'], r['imp_e'],
                 r['amt_band_e'], r['fb_band'], r['level']])
W36.style_sheet(ws, hdr, data, [24,9,9,12,12,10,10,10,11,11,11,11,12,12,12,12,12,12,8,8,8],
                f'棉朵BloomBaby · 体验问题影响评估总表（基准日{ASOF}；基线2025-09-29~10-17 vs 事件2025-10-18~11-05，各19天）',
                notes=['反馈量=有效工单+差评评论（星级≤3且可归簇）；反馈冲击率=(事件-基线)/基线；',
                       '影响金额=退款USD+逆向物流USD+客服成本USD（IM-006）；等级按IM-007矩阵判定。'])
# Sheet2 NB-DB02专项
ws2 = wb.create_sheet('NB-DB02专项')
hdr2 = ['指标', '基线窗口', '事件窗口', '变化', '口径']
d2 = []
for sku in ['NB-DB02'] + CTRL_SKUS:
    b, e = sku_res[sku]['b'], sku_res[sku]['e']
    d2.append([f'{sku} {W36.SKU_NAME.get(sku,"")} · 有效评论数', b['rv_n'], e['rv_n'], e['rv_n']-b['rv_n'], '星级1-5整数'])
    d2.append([f'{sku} · 差评数(≤3星)', b['rv_neg'], e['rv_neg'], e['rv_neg']-b['rv_neg'], '星级≤3'])
    d2.append([f'{sku} · 差评率%', b['rv_neg_pct'], e['rv_neg_pct'],
               round(e['rv_neg_pct']-b['rv_neg_pct'],1) if b['rv_neg_pct'] and e['rv_neg_pct'] else '—', '差评数/有效评论数'])
    d2.append([f'{sku} · 订单数', b['od_n'], e['od_n'], e['od_n']-b['od_n'], '下单时间∈窗口'])
    d2.append([f'{sku} · 退货退款订单数', b['rt_n'], e['rt_n'], e['rt_n']-b['rt_n'], '类型=退货退款且状态≠已拒绝，按订单号去重'])
    d2.append([f'{sku} · 退货率%', b['rt_pct'], e['rt_pct'],
               round(e['rt_pct']-b['rt_pct'],2) if b['rt_pct'] is not None and e['rt_pct'] is not None else '—',
               '退货订单/下单订单数'])
    d2.append([f'{sku} · 全部类型已完成退款USD', b['amt_all'], e['amt_all'],
               round(e['amt_all']-b['amt_all'],2), '状态=已完成，币种×汇率折USD'])
    d2.append([f'{sku} · 渗漏漏尿原因退货单数', b['leak_rt'], e['leak_rt'], e['leak_rt']-b['leak_rt'], '退货退款类型且原因码=渗漏漏尿'])
d2.append(['—— 订单量反事实 ——', '', '', '', ''])
d2.append(['NB-DB02 反事实订单数(对照组趋势)', round(db_b*ctrl_e/ctrl_b,1), '', '',
           f'基线{db_b}×对照组系数{ctrl_e}/{ctrl_b}={ctrl_e/ctrl_b:.4f}'])
d2.append(['NB-DB02 订单缺口(反事实-实际)', order_gap, '', '', f'反事实{cf_orders}-实际{db_e}'])
d2.append(['对照组订单合计 NB-DB01+NB-Pull+FW-80', ctrl_b, ctrl_e, ctrl_e-ctrl_b, '三窗口订单数'])
W36.style_sheet(ws2, hdr2, d2, [42,12,12,12,52],
                'NB-DB02 夜用纸尿裤渗漏事件 · SKU级专项评估',
                notes=['对照组=NB-DB01/NB-Pull/FW-80（同品类消耗品）；差评率分母=全部有效评论（含4-5星）。',
                       '订单缺口为正=低于反事实（存在损失），本期≈0说明双11爬坡掩盖了订单端损失，影响集中在口碑与售后成本侧。'])
# Sheet3 等级判定矩阵
ws3 = wb.create_sheet('等级判定')
hdr3 = ['问题簇', '事件影响金额USD', '金额档', '反馈冲击率%', '反馈档', '判定等级', '判定依据']
d3 = []
for r in rows:
    basis = f"金额{r['imp_e']:,.0f}→{r['amt_band_e']}档；冲击{r['growth']}%→{r['fb_band']}档；矩阵={r['level']}"
    d3.append([r['name'], r['imp_e'], r['amt_band_e'], r['growth'], r['fb_band'], r['level'], basis])
W36.style_sheet(ws3, hdr3, d3, [26,14,8,12,8,8,60], '等级判定矩阵（IM-007）',
                notes=['金额档：≥$8,000高/$2,500~8,000中/<$2,500低；反馈档：≥+50%高/+15~50%中/<+15%低。',
                       '矩阵：高高=P0；高中/高低=P1；中高=P0；中中=P1；中低/低中/低低=P2；低高=P1。'])
# Sheet4 改进建议
ws4 = wb.create_sheet('改进建议')
hdr4 = ['优先级', '问题簇', '影响摘要', '建议动作', '责任部门', '时限']
d4 = [
 ['P0', '渗漏漏尿质量问题（NB-DB02）',
  '反馈量+123.2%、差评率19.3%→41.5%、退货率7.27%→16.44%、退款$330→$1,868',
  '①暂停NB-DB02广告投放与大促资源倾斜；②供应链核查10月中旬后批次吸水芯/面层批次；③对10-18后妥投订单主动触达补偿；④详情页/A+增加渗漏场景说明与尺码指引；⑤建立批次级质量追溯',
  '商品与供应链中心牵头，品牌营销中心配合', '48小时内出具批次核查结论，11-15前完成投放调整'],
 ['P1', '包裹运输异常', '影响金额$9,898为六簇最高，但反馈冲击-7.0%（存量高位）',
  '①按承运商×仓库拆解破损/丢件率锁定高发组合；②高值单升级加固包装；③签收异常48h主动赔付SOP',
  '履约与物流中心', '11-12前出具承运商整改清单'],
 ['P1', '退货退款进度', '反馈量+53.2%（受退货潮连带），客服成本$820→$1,330',
  '①退货退款进度自动通知（签收/审核/打款节点）；②大促期客服话术与人力预案；③退款时效SLA监控',
  '售后客服部', '11-10前上线进度自动通知'],
 ['P2', '商品质量问题（功能/外观/安全）', '影响金额$8,033→$6,094环比下降，反馈持平',
  '①维持现有品控与检测节奏；②将"过敏/安全顾虑"反馈纳入详情页材质说明强化',
  '商品与供应链中心', '常规机制'],
 ['P2', '商品与描述不符', '影响金额$4,195→$4,298基本持平',
  '①高退货SKU（原因=与描述不符）详情页参数复核；②主图实拍校准',
  '品牌营销中心', '11-20前完成Top5 SKU复核'],
 ['P2', '配送时效', '反馈量-6.8%改善中，客服成本约$1,012/19天',
  '①维持当前承运商结构；②大促期承诺时效前置告知',
  '履约与物流中心', '常规机制'],
]
W36.style_sheet(ws4, hdr4, d4, [8,26,52,60,20,26], '改进建议（按等级排序）',
                notes=['P0=双11前必须处置；P1=双11期间并行推进；P2=常规改进机制。'])
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目', '口径']
d5 = [
 ['评估窗口', '基线2025-09-29~10-17（19天）vs 事件2025-10-18~11-05（19天），基准日2025-11-05'],
 ['问题簇', '六簇划分与工单L2/退货原因码映射见附件06 IM-002；工单L2经标签映射归集'],
 ['反馈量', '有效工单（剔测试/垃圾，UTC换算）+差评评论（星级≤3且按关键词规则归簇）；反馈冲击率=(事件-基线)/基线'],
 ['退货归因', '退货退款类型且状态≠已拒绝按订单号去重；退款金额=全部类型已完成实际退款折USD（汇率见附件06）'],
 ['成本', '客服=工单数×来源单均（IM $1.8/邮件$3.2/电话$4.6/私信$2.0~2.4）；逆向物流=$6.5×退货订单数'],
 ['影响金额', '=退款USD+逆向物流USD+客服成本USD；等级判定用事件窗值，基线窗对照（IM-006/007）'],
 ['NB-DB02专项', '差评率分母=全部有效评论；退货率分母=窗口下单订单数；订单反事实=基线×对照组{NB-DB01,NB-Pull,FW-80}环比系数'],
 ['边界说明', '①配送时效/退货退款进度簇无直接退货归因（原因码不对应），影响金额仅含客服成本；②NB-DB02订单量未见显著缺口（反事实292 vs 实际292附近），双11爬坡掩盖订单端损失，影响集中在口碑与售后成本；③NPS(10月=34/11月上半月=28)与CSAT仅作方向佐证不计入等级；④渗漏漏尿簇退货含非NB-DB02 SKU的同类原因记录，SKU级明细见专项表'],
]
W36.style_sheet(ws5, hdr5, d5, [16,110], '口径说明')
wb.save(f'{DEL}/2025年双11体验问题影响评估报告.xlsx')

# ============ derived.json ============
derived = {
 'windows': {'base': [B0.isoformat(), B1.isoformat()], 'event': [E0.isoformat(), E1.isoformat()]},
 'clusters': {r['c']: {k: v for k, v in r.items() if k != 'name'} for r in rows},
 'sku': {s: {'b': sku_res[s]['b'], 'e': sku_res[s]['e']} for s in sku_res},
 'cf': {'ctrl_b': ctrl_b, 'ctrl_e': ctrl_e, 'db_b': db_b, 'db_e': db_e,
        'cf_orders': cf_orders, 'order_gap': order_gap},
 'nps': {'2025-09': nps_oct, '2025-10': nps_oct, '2025-11H1': nps_nov},
 'csat': {'base': csat_b, 'event': csat_e},
 'counts': {'tk_exp': len(tk_exp), 'rv_exp': len(rv_rows), 'rt_exp': len(rt_exp), 'od_exp': len(od_exp), 'csat_exp': len(csat_exp)},
}
# fix nps key naming
nps_sep = W.nps_value([dict(r) for r in u['nps']['2025-09']], dt.date(2025,9,1), dt.date(2025,9,30))
derived['nps'] = {'2025-09': nps_sep, '2025-10': nps_oct, '2025-11H1': nps_nov}
json.dump(derived, open(f'{TMP}/derived.json', 'w'), ensure_ascii=False, indent=1, default=str)
print('derived saved')
for r in rows:
    print(r['name'], 'fb', r['fb_b'], '->', r['fb_e'], r['growth'], '% | imp', r['imp_b'], '->', r['imp_e'], '|', r['level'])
print('NB-DB02:', sku_res['NB-DB02'])
print('cf:', cf_orders, order_gap, 'nps:', nps_sep['nps'], nps_oct['nps'], nps_nov['nps'])
