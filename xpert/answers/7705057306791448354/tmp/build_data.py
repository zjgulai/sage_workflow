#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057306791448354 · 客户分层与画像工作流/整合客户行为数据
场景：独立站行为埋点+订单+客服数据整合为CDP客户行为底表
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
整合逻辑=附件05 BI-01~09 规则的程序化实现，所有数字可复算。
"""
import json, os, sys
from datetime import date, datetime, timedelta
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave41'))
import wave41_master as W
import wave08_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.D
WIN_S = W.WIN_START.isoformat()   # 2025-07-01
WIN_E = W.WIN_END.isoformat()     # 2025-10-31
CUST_IDS = {c['id'] for c in D['customers']}
CUST_CH = {c['id']: c['channel'] for c in D['customers']}
CUST_CO = {c['id']: c['country'] for c in D['customers']}

# ============ BI-01~05：事件清洗与归属 ============
ETYPES = ['page_view', 'product_view', 'search', 'add_to_cart', 'remove_from_cart',
          'begin_checkout', 'purchase_success']

def parse_ts(s):
    """返回 datetime 或 None（BI-02 时间戳异常）"""
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None

records = []
n_bad_ts = 0
n_out_win = 0
for e in W.WEB_EVENTS:
    t = parse_ts(e['event_time'])
    if t is None:
        n_bad_ts += 1
        continue
    dstr = t.date().isoformat()
    if not (WIN_S <= dstr <= WIN_E):
        n_out_win += 1
        continue
    records.append(dict(e, _dt=t))

# BI-05 去重：同一 visitor_id+event_type+sku_code 60秒滚动窗口仅保留首条
groups = defaultdict(list)
for i, r in enumerate(records):
    groups[(r['visitor_id'], r['event_type'], r['sku_code'])].append(i)
dup_removed = 0
keep = set(range(len(records)))
for key, idxs in groups.items():
    idxs.sort(key=lambda i: (records[i]['_dt'], records[i]['event_id']))
    last_kept_t = None
    for i in idxs:
        t = records[i]['_dt']
        if last_kept_t is not None and (t - last_kept_t).total_seconds() <= 60:
            keep.discard(i); dup_removed += 1
        else:
            last_kept_t = t
records = [r for i, r in enumerate(records) if i in keep]

# BI-04 ID归属：①user_id命中客户主数据 ②visitor_id映射表 ③未注册访客
n_by_user = n_by_visitor = n_unmatched = 0
n_user_bad = n_visitor_bad = 0
unmatched_reason = Counter()
customer_events = defaultdict(list)   # cid -> [event]
anon_events = []                       # 未注册访客事件
for r in records:
    uid = r['user_id'].strip()
    vid = r['visitor_id']
    resolved = None
    if uid:
        if uid in CUST_IDS:
            resolved = uid; n_by_user += 1
        else:
            n_user_bad += 1
            unmatched_reason['user_id不在客户主数据'] += 1
    if resolved is None:
        if vid in W.VISITOR_TO_CUST:
            resolved = W.VISITOR_TO_CUST[vid]; n_by_visitor += 1
        else:
            resolved = None
            n_visitor_bad += 1
            unmatched_reason['visitor_id不在映射表'] += 1
    if resolved:
        customer_events[resolved].append(r)
    else:
        n_unmatched += 1
        anon_events.append(r)
        unmatched_reason['归入未注册访客桶'] += 1

# BI-06/07：客户级会话与指标（会话按客户解析后事件流，间隔>30min为新会话）
def cust_metrics(cid):
    evs = sorted(customer_events.get(cid, []), key=lambda e: (e['_dt'], e['event_id']))
    type_cnt = Counter()
    first_t = evs[0]['_dt'] if evs else None
    last_t = evs[-1]['_dt'] if evs else None
    active_days = {e['_dt'].date().isoformat() for e in evs}
    sess = []
    prev = None
    for e in evs:
        type_cnt[e['event_type']] += 1
        if prev is None or (e['_dt'] - prev).total_seconds() > 1800:
            sess.append([])
        sess[-1].append(e); prev = e['_dt']
    n_sess = len(sess)
    cart_sess = purch_sess = cart_no_purch = 0
    for s in sess:
        types = {e['event_type'] for e in s}
        hc = 'add_to_cart' in types; hp = 'purchase_success' in types
        if hc: cart_sess += 1
        if hp: purch_sess += 1
        if hc and not hp: cart_no_purch += 1
    return dict(n_events=len(evs), n_sessions=n_sess,
                type_cnt=type_cnt, first=first_t, last=last_t,
                active_days=len(active_days), cart_sess=cart_sess,
                purch_sess=purch_sess, cart_no_purch=cart_no_purch)

# 订单/客诉窗口指标
ORD_WIN = defaultdict(lambda: [0, 0.0])
for o in D['orders']:
    od = o['date']
    if WIN_S <= od <= WIN_E and o['status'] == '已完成':
        ORD_WIN[o['cust_id']][0] += 1
        ORD_WIN[o['cust_id']][1] += o['pay_amount']
CP_WIN = Counter()
for cp in D['complaints']:
    if WIN_S <= cp['date'] <= WIN_E:
        CP_WIN[cp['cust_id']] += 1

# ============ 客户行为汇总（范围=映射表客户 ∪ 窗口内有效订单客户） ============
ORD_CUST_WIN = set(ORD_WIN.keys())
SCOPE = sorted(set(W.VISITOR_MAP.keys()) | ORD_CUST_WIN)
MAPPED_SET = set(W.VISITOR_MAP.keys())
ROWS = []
status_dist = Counter()
for cid in SCOPE:
    m = cust_metrics(cid)   # 未映射客户无任何可解析事件 → 全0
    ow = ORD_WIN.get(cid, [0, 0.0])
    nc = CP_WIN.get(cid, 0)
    has_ev = m['n_events'] > 0
    has_ord = ow[0] > 0
    if has_ev and has_ord: st = '完整行为画像'
    elif has_ev: st = '行为活跃未购'
    elif has_ord: st = '仅订单无站内行为'
    else: st = '窗口内无行为记录'
    status_dist[st] += 1
    mapped_flag = '是' if cid in MAPPED_SET else '否'
    tc = m['type_cnt']
    ROWS.append(dict(
        cust_id=cid, channel=CUST_CH[cid], country=CUST_CO[cid],
        n_events=m['n_events'], n_sessions=m['n_sessions'],
        page_view=tc.get('page_view', 0), product_view=tc.get('product_view', 0),
        search=tc.get('search', 0), add_to_cart=tc.get('add_to_cart', 0),
        remove_from_cart=tc.get('remove_from_cart', 0), begin_checkout=tc.get('begin_checkout', 0),
        purchase_success=tc.get('purchase_success', 0),
        cart_sess=m['cart_sess'], purch_sess=m['purch_sess'], cart_no_purch=m['cart_no_purch'],
        first=m['first'].isoformat(timespec='seconds') if m['first'] else '—',
        last=m['last'].isoformat(timespec='seconds') if m['last'] else '—',
        active_days=m['active_days'],
        ord_n=ow[0], ord_amt=round(ow[1], 2), n_complaints=nc, status=st,
        mapped=mapped_flag))

# 未注册访客桶统计（会话按visitor_id）
anon_by_vid = defaultdict(list)
for e in anon_events:
    anon_by_vid[e['visitor_id']].append(e)
anon_sessions = 0
for vid, evs in anon_by_vid.items():
    evs.sort(key=lambda e: e['_dt'])
    prev = None
    for e in evs:
        if prev is None or (e['_dt'] - prev).total_seconds() > 1800:
            anon_sessions += 1
        prev = e['_dt']
ANON_VIS_COUNT = len(anon_by_vid)
ANON_EV_COUNT = len(anon_events)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4); WRAP = Alignment(wrap_text=True, vertical='top')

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
            if isinstance(v, float):
                c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(freeze, 1)

# ---------- 附件01 CDP访客ID映射表 ----------
def _h2(*a):
    import zlib
    return (zlib.crc32('|'.join(str(x) for x in a).encode()) % 9973) / 9973.0

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '访客ID映射'
hdr = ['客户ID', 'visitor_id', '绑定来源', '绑定日期']
data = []
for cid in sorted(W.VISITOR_MAP.keys()):
    for vid in W.VISITOR_MAP[cid]:
        bd = '2025-06-15' if _h2(cid, vid) < 0.5 else '2025-09-20'
        data.append([cid, vid, '注册时写入' if _h2(cid, vid, 'src') < 0.8 else '客服补录', bd])
data.sort(key=lambda r: (r[0], r[1]))
style_sheet(ws, hdr, data, [10, 12, 14, 12],
            '棉朵BloomBaby · CDP项目 · 附件01 访客ID映射表（780名客户，含换设备第二访客ID）',
            notes=['口径说明：①visitor_id为独立站埋点匿名访客标识；②一个客户可对应多个visitor_id（换设备/清缓存）；③映射表仅收录已绑定客户的visitor_id，未注册访客不在表内；④绑定日期为首次识别日期。'])
wb.save(os.path.join(ATT, '附件01_CDP访客ID映射表.xlsx'))

# ---------- 附件02 站内行为事件流 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为事件流'
hdr = ['event_id', 'event_time', 'visitor_id', 'user_id', 'event_type', 'sku_code', 'category', 'value_usd']
data = [[e['event_id'], e['event_time'], e['visitor_id'], e['user_id'], e['event_type'],
         e['sku_code'], e['category'], e['value_usd']] for e in W.WEB_EVENTS]
style_sheet(ws, hdr, data, [13, 20, 12, 10, 18, 11, 9, 11],
            f'棉朵BloomBaby · 附件02 独立站行为事件流（埋点导出{len(W.WEB_EVENTS)}条，原始未清洗）',
            notes=['口径说明：①event_time为埋点上报时间（ISO格式，存在少量格式异常与窗口外边缘数据，须按BI-02/03清洗）；②user_id为已登录客户ID，可能为空或为无法解析值；③value_usd仅begin_checkout/purchase_success可能非零；④事件按上报时间排序导出，未做去重。'])
wb.save(os.path.join(ATT, '附件02_独立站行为事件流.xlsx'))

# ---------- 附件03 订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单ID', '客户ID', '下单日期', '渠道', '国家/站点', 'SKU编码', '一级类目', '数量', '商品金额USD', '优惠券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券']
data = [[o['order_id'], o['cust_id'], o['date'], o['channel'], o['country'], o['sku'], o['cat'],
         o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'], o['status'], o['coupon']]
        for o in D['orders']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 10, 11, 9, 7, 12, 14, 12, 10, 14],
            f'棉朵BloomBaby · 附件03 订单明细（{min(o["date"] for o in D["orders"])} ~ {max(o["date"] for o in D["orders"])}，全量{len(D["orders"])}笔）',
            notes=['口径说明：①金额单位USD（已按2025-10汇率折算）；②商品金额=SKU标价×数量（券前）；③实付金额=商品金额−优惠券抵扣；④订单状态：已完成/已退款/退货中；⑤跨渠道订单（Amazon/TikTok/MercadoLibre等）不产生独立站埋点事件。'])
wb.save(os.path.join(ATT, '附件03_订单明细.xlsx'))

# ---------- 附件04 客诉与售后 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客诉记录'
hdr = ['客诉编号', '客户ID', '客诉日期', '渠道', '问题类型', '关联订单ID', '处理状态']
data = [[cp['cid'], cp['cust_id'], cp['date'], cp['channel'], cp['type'], cp['order_id'], cp['status']] for cp in D['complaints']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 16, 13, 10],
            '棉朵BloomBaby · 附件04 客诉与售后记录（2025-08~2025-11）',
            notes=['口径说明：①本表为客服系统导出的客诉工单，按客诉日期归属；②同一客户可有多条客诉；③问题类型为受理分类；④处理状态取快照时点状态。'])
wb.save(os.path.join(ATT, '附件04_客诉与售后记录.xlsx'))

# ---------- 附件05 行为数据整合规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整合规则'
hdr = ['规则编号', '规则名称', '判定/计算口径', '适用说明']
rules = [
 ['BI-00', '客户范围', '客户明细范围=窗口内（2025-07-01~10-31）有有效订单或有可解析行为事件的客户并集：①附件01映射表全部客户（可解析事件）；②窗口内有状态"已完成"订单但不在映射表的客户（未接入埋点，行为指标记0）', '未接入埋点的订单客户须保留在底表中并标注'],
 ['BI-01', '统计窗口', '行为指标统计窗口=2025-07-01~2025-10-31（含端点）；订单/客诉关联指标取下单/客诉日期落在同一窗口内的记录', '窗口外数据不参与任何客户级聚合'],
 ['BI-02', '时间戳异常', 'event_time无法解析为有效日期时间（含格式损坏、非法日期）→计入"时间戳异常"，不参与去重/归属/聚合', '先清洗再归属'],
 ['BI-03', '窗口外事件', 'event_time合法但落在2025-07-01~10-31之外→计入"窗口外事件"，不参与去重/归属/聚合', '含埋点边缘数据'],
 ['BI-04', '客户归属判定', '按优先级：①事件user_id非空且命中附件01映射的客户主数据→归属该客户（method=user_id）；②user_id为空或不在客户主数据→按visitor_id查附件01映射表归属（method=visitor_id）；③均无法解析→归入"未注册访客"桶，不进客户明细', 'user_id优先于visitor_id；无法解析的user_id/visitor_id分别计数'],
 ['BI-05', '事件去重', '同一visitor_id+event_type+sku_code的事件按event_time排序，60秒滚动窗口内的后续事件视为重复，仅保留时间最早一条；去重在窗口过滤后、归属判定前执行', '重复事件不计入任何指标'],
 ['BI-06', '会话划分', '对每名客户，将BI-04归属到该客户的有效事件按event_time排序，相邻事件间隔>30分钟视为新会话；会话数=该客户会话总数', '会话在客户级事件流上划分'],
 ['BI-07', '行为指标口径', '事件类型计数=各类事件去重后数量；加购会话=含≥1个add_to_cart事件的会话；下单会话=含≥1个purchase_success事件的会话；加购未购会话=含add_to_cart但无purchase_success的会话；活跃天数=有事件的不同自然日数；首/末次行为时间=客户全部有效事件的最早/最晚时间', '会话级指标按BI-06会话判定'],
 ['BI-08', '关联指标口径', '窗口内订单数/金额=该客户订单中下单日期∈窗口且状态="已完成"的笔数与实付金额合计；窗口内客诉数=附件04中客诉日期∈窗口的工单数', '订单/客诉与行为事件分属不同系统，独立统计不强制勾稽'],
 ['BI-09', '异常与未匹配口径', '未注册访客桶=BI-04③无法解析的全部事件，按visitor_id聚合报告访客数/事件数/会话数；user_id无法解析数=BI-04中user_id非空但不在客户主数据的事件数；visitor_id未注册码数=visitor_id不在映射表的事件数（两者可重叠计数）', '异常明细须可回查到原始事件'],
]
style_sheet(ws, hdr, rules, [10, 18, 95, 32],
            '棉朵BloomBaby · CDP项目 · 附件05 行为数据整合规则（BI-01~09）',
            notes=['说明：本规则为整合底表的唯一口径；处理顺序=BI-02/03时间清洗→BI-05去重→BI-04归属→BI-06会话→BI-07/08聚合→BI-09异常汇总，不得跳步。'])
wb.save(os.path.join(ATT, '附件05_行为数据整合规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户行为汇总'
hdr = ['客户ID', '注册渠道', '国家', '是否接入埋点', '行为事件数', '会话数', 'page_view', 'product_view', 'search',
       'add_to_cart', 'remove_from_cart', 'begin_checkout', 'purchase_success',
       '加购会话数', '下单会话数', '加购未购会话数', '首次行为时间', '末次行为时间', '活跃天数',
       '窗口内订单数', '窗口内订单金额USD', '窗口内客诉数', '整合状态']
data = [[r['cust_id'], r['channel'], r['country'], r['mapped'], r['n_events'], r['n_sessions'],
         r['page_view'], r['product_view'], r['search'], r['add_to_cart'], r['remove_from_cart'],
         r['begin_checkout'], r['purchase_success'], r['cart_sess'], r['purch_sess'],
         r['cart_no_purch'], r['first'], r['last'], r['active_days'],
         r['ord_n'], r['ord_amt'], r['n_complaints'], r['status']] for r in ROWS]
style_sheet(ws, hdr, data, [10, 20, 8, 11, 10, 8, 9, 11, 8, 11, 13, 14, 15, 10, 10, 14, 20, 20, 8, 11, 16, 11, 14],
            f'棉朵BloomBaby · 客户行为数据整合底表（窗口2025-07-01~10-31，客户范围={len(SCOPE)}名=映射表∪窗口内订单客户）',
            notes=['口径：全部指标按附件05 BI-01~09计算；事件数为去重后归属到该客户的有效事件；会话按客户级事件流30分钟间隔划分；订单/客诉为窗口内独立统计；"是否接入埋点"=是否在附件01映射表中。'], freeze=4)

ws2 = wb.create_sheet('整合状态分布')
hdr2 = ['统计项', '数值', '占比(分母=%d)' % len(SCOPE)]
data2 = []
for st in ['完整行为画像', '行为活跃未购', '仅订单无站内行为', '窗口内无行为记录']:
    n = status_dist.get(st, 0)
    data2.append([f'整合状态-{st}', n, f'{n}/{len(SCOPE)}={n / len(SCOPE) * 100:.1f}%'])
data2 += [
 ['客户行为事件总数(去重后归属)', sum(r['n_events'] for r in ROWS), f"{sum(r['n_events'] for r in ROWS)}/{len(SCOPE)}={sum(r['n_events'] for r in ROWS) / len(SCOPE):.1f}条/人"],
 ['客户会话总数', sum(r['n_sessions'] for r in ROWS), f"{sum(r['n_sessions'] for r in ROWS)}/{len(SCOPE)}={sum(r['n_sessions'] for r in ROWS) / len(SCOPE):.1f}次/人"],
 ['加购未购会话总数', sum(r['cart_no_purch'] for r in ROWS), '—'],
 ['窗口内有效订单总数', sum(r['ord_n'] for r in ROWS), '—'],
 ['窗口内订单金额合计USD', round(sum(r['ord_amt'] for r in ROWS), 2), '—'],
 ['窗口内客诉总数', sum(r['n_complaints'] for r in ROWS), '—'],
 ['未注册访客数', ANON_VIS_COUNT, '不进客户明细'],
 ['未注册访客事件数', ANON_EV_COUNT, '—'],
 ['未注册访客会话数', anon_sessions, '—'],
]
style_sheet(ws2, hdr2, data2, [30, 14, 24], '棉朵BloomBaby · 整合状态分布与汇总指标')

ws3 = wb.create_sheet('异常与未匹配')
hdr3 = ['异常类型', '数量', '说明']
data3 = [
 ['时间戳格式异常(BI-02)', n_bad_ts, 'event_time无法解析为日期时间，不参与任何聚合'],
 ['窗口外事件(BI-03)', n_out_win, '合法时间戳但落在2025-07-01~10-31之外，不参与聚合'],
 ['重复事件剔除(BI-05)', dup_removed, '同visitor_id+event_type+sku_code在60秒内的后续事件'],
 ['user_id无法解析(BI-04)', n_user_bad, 'user_id非空但不在客户主数据，回退visitor_id判定'],
 ['visitor_id未注册码(BI-04)', n_visitor_bad, 'visitor_id不在附件01映射表'],
 ['未注册访客事件合计', n_unmatched, 'BI-04③无法解析归属的全部事件'],
 ['未注册访客数(去重后visitor)', ANON_VIS_COUNT, '未注册访客桶内独立visitor_id数'],
 ['未注册访客事件数', ANON_EV_COUNT, '—'],
 ['未注册访客会话数', anon_sessions, '按visitor_id 30分钟间隔划分'],
]
style_sheet(ws3, hdr3, data3, [34, 12, 70], '棉朵BloomBaby · 异常与未匹配汇总（BI-09口径）')

ws4 = wb.create_sheet('口径说明')
notes4 = [
 '1. 统计窗口=2025-07-01~2025-10-31（含端点）；处理顺序=BI-02/03时间清洗→BI-05去重→BI-04归属→BI-06会话→BI-07/08聚合→BI-09异常汇总。',
 '2. 有效事件=时间戳合法+窗口内+去重后保留；user_id优先归属，visitor_id映射表兜底，均无法解析归未注册访客桶。',
 '3. 会话=客户级事件流上相邻事件间隔>30分钟形成的新会话；加购会话含add_to_cart、下单会话含purchase_success、加购未购会话=加购且无下单。',
 '4. 窗口内订单数/金额仅计状态"已完成"且下单日期在窗口内的订单；客诉按客诉日期在窗口内计数；两系统独立统计不强制勾稽（站内purchase_success事件与订单存在埋点覆盖差异）。',
 '5. 未注册访客桶不进客户明细，仅在异常表汇总访客数/事件数/会话数；user_id与visitor_id无法解析计数可重叠。',
 '6. 客户范围=窗口内有有效订单或有可解析行为事件的客户并集（BI-00）；未接入埋点的订单客户行为指标记0并标注"是否接入埋点=否"；全部指标可由附件01-05独立复算。',
]
for i, n in enumerate(notes4, 1):
    ws4.cell(i, 1, n).alignment = WRAP
ws4.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '客户行为数据整合底表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, status_dist=dict(status_dist), scope=len(SCOPE),
               mapped_count=len(MAPPED_SET), unmapped_count=len(SCOPE) - len(MAPPED_SET),
               n_bad_ts=n_bad_ts, n_out_win=n_out_win, dup_removed=dup_removed,
               n_by_user=n_by_user, n_by_visitor=n_by_visitor, n_unmatched=n_unmatched,
               n_user_bad=n_user_bad, n_visitor_bad=n_visitor_bad,
               anon_visitors=ANON_VIS_COUNT, anon_events=ANON_EV_COUNT, anon_sessions=anon_sessions,
               total_events_file=len(W.WEB_EVENTS),
               after_time_clean=len(records) + dup_removed, kept_events=len(records),
               orders=len(D['orders']), complaints=len(D['complaints'])),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('status:', dict(status_dist))
print('clean: bad_ts', n_bad_ts, 'out_win', n_out_win, 'dup_removed', dup_removed)
print('resolve: user', n_by_user, 'visitor', n_by_visitor, 'unmatched', n_unmatched,
      'user_bad', n_user_bad, 'visitor_bad', n_visitor_bad)
print('anon:', ANON_VIS_COUNT, 'visitors,', ANON_EV_COUNT, 'events,', anon_sessions, 'sessions')
print('customer events total:', sum(r['n_events'] for r in ROWS),
      'sessions:', sum(r['n_sessions'] for r in ROWS),
      'cart_no_purch:', sum(r['cart_no_purch'] for r in ROWS))
