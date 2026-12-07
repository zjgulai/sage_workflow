#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057756105477929 · 客户分层与画像工作流/整合客户行为数据
场景：双11投放启动前，整合广告触达+内容互动+订单数据为CDP客户营销轨迹底表
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
整合逻辑=附件05 MK-00~09 规则的程序化实现，所有数字可复算。
"""
import json, os, sys, hashlib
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
AW_S = W.AD_WIN_START            # 2025-07-15 广告触达/归因窗口起点
AW_E = W.AD_WIN_END              # 2025-10-31
CUST_CH = {c['id']: c['channel'] for c in D['customers']}
CUST_CO = {c['id']: c['country'] for c in D['customers']}

# 邮件身份：E_+sha1(customer_id@bloombaby.example)前8位（与内容事件生成口径一致）
def email_hash(cid):
    return 'E_' + hashlib.sha1(f'{cid}@bloombaby.example'.encode()).hexdigest()[:8].upper()

EMAIL_TO_CUST = {email_hash(cid): cid for cid in W.AD_ID_MAP.keys()}

# ============ MK-02/03：广告触达清洗与去重 ============
def parse_ts(s):
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None

t_raw = len(W.AD_TOUCHES)
t_bad_ts = 0
t_out_win = 0
touch_recs = []
for e in W.AD_TOUCHES:
    t = parse_ts(e['touch_time'])
    if t is None:
        t_bad_ts += 1
        continue
    if not (AW_S <= t.date() <= AW_E):
        t_out_win += 1
        continue
    touch_recs.append(dict(e, _dt=t))

# MK-04 去重：同一uid_hash+campaign_id+event_type 60秒滚动窗口仅保留首条
groups = defaultdict(list)
for i, r in enumerate(touch_recs):
    groups[(r['uid_hash'], r['campaign_id'], r['event_type'])].append(i)
t_dup_removed = 0
keep = set(range(len(touch_recs)))
for key, idxs in groups.items():
    idxs.sort(key=lambda i: (touch_recs[i]['_dt'], touch_recs[i]['touch_id']))
    last_kept_t = None
    for i in idxs:
        t = touch_recs[i]['_dt']
        if last_kept_t is not None and (t - last_kept_t).total_seconds() < 60:
            keep.discard(i); t_dup_removed += 1
        else:
            last_kept_t = t
touch_recs = [r for i, r in enumerate(touch_recs) if i in keep]

# MK-05 ID归属：uid_hash → 附件01映射表（广告平台uid或email_hash）；未识别→异常桶
t_by_user = t_unmatched = t_user_bad = 0
unmatched_uids = Counter()
touch_by_cust = defaultdict(list)     # cid -> [touch]
anon_touches = []
for r in touch_recs:
    uid = r['uid_hash']
    if uid in W.AD_UID_TO_CUST:
        cid, plat = W.AD_UID_TO_CUST[uid]
        touch_by_cust[cid].append(r); t_by_user += 1
    elif uid in EMAIL_TO_CUST:
        cid = EMAIL_TO_CUST[uid]
        touch_by_cust[cid].append(r); t_by_user += 1
    else:
        t_unmatched += 1
        unmatched_uids[uid] += 1
        anon_touches.append(r)

# ============ MK-02/04/06：内容互动清洗、去重、归属 ============
c_raw = len(W.CONTENT_EVENTS)
c_bad_ts = 0   # 内容事件生成无坏格式，但保留口径一致的检查
c_out_win = 0
content_recs = []
for e in W.CONTENT_EVENTS:
    t = parse_ts(e['event_time'])
    if t is None:
        c_bad_ts += 1
        continue
    if not (AW_S <= t.date() <= AW_E):
        c_out_win += 1
        continue
    content_recs.append(dict(e, _dt=t))

# 内容去重：同一uid_hash+source+event_type+ref_id 60秒滚动窗口仅保留首条
cgroups = defaultdict(list)
for i, r in enumerate(content_recs):
    cgroups[(r['uid_hash'], r['source'], r['event_type'], r['ref_id'])].append(i)
c_dup_removed = 0
ckeep = set(range(len(content_recs)))
for key, idxs in cgroups.items():
    idxs.sort(key=lambda i: (content_recs[i]['_dt'], content_recs[i]['event_id']))
    last_kept_t = None
    for i in idxs:
        t = content_recs[i]['_dt']
        if last_kept_t is not None and (t - last_kept_t).total_seconds() < 60:
            ckeep.discard(i); c_dup_removed += 1
        else:
            last_kept_t = t
content_recs = [r for i, r in enumerate(content_recs) if i in ckeep]

# 内容归属：TikTok LIVE的uid_hash为广告平台uid（或匿名T_A uid）；Email为E_ hash
c_by_user = c_unmatched = 0
c_unmatched_uids = Counter()
content_by_cust = defaultdict(list)
anon_content = []
def resolve_content_uid(uid):
    """返回 customer_id 或 None"""
    if uid in W.AD_UID_TO_CUST:
        return W.AD_UID_TO_CUST[uid][0]
    if uid in EMAIL_TO_CUST:
        return EMAIL_TO_CUST[uid]
    return None

for r in content_recs:
    cid = resolve_content_uid(r['uid_hash'])
    if cid:
        content_by_cust[cid].append(r); c_by_user += 1
    else:
        c_unmatched += 1
        c_unmatched_uids[r['uid_hash']] += 1
        anon_content.append(r)

# ============ MK-07/08：末次点击归因（下单日期前7天含当日，自然日粒度） ============
LOOKBACK = 7
# 每客户已解析点击列表（按时间排序）
cust_clicks = {}
for cid, evs in touch_by_cust.items():
    clicks = sorted([e for e in evs if e['event_type'] == 'click'], key=lambda e: (e['_dt'], e['touch_id']))
    cust_clicks[cid] = clicks

# 窗口内有效订单（状态=已完成，下单日期∈[AW_S,AW_E]）
win_orders_by_cust = defaultdict(list)
for o in D['orders']:
    od = o['date']
    if AW_S.isoformat() <= od <= AW_E.isoformat() and o['status'] == '已完成':
        win_orders_by_cust[o['cust_id']].append(o)

def attribute_order(cid, order_date_str):
    """末次点击归因：返回 (platform, campaign_id, campaign_name, click_time) 或 None"""
    clicks = cust_clicks.get(cid, [])
    od = date.fromisoformat(order_date_str)
    lo = od - timedelta(days=LOOKBACK)
    best = None
    for c in clicks:
        cd = c['_dt'].date()
        if lo <= cd <= od:
            if best is None or (c['_dt'], c['touch_id']) > (best['_dt'], best['touch_id']):
                best = c
    if best is None:
        return None
    return (best['platform'], best['campaign_id'], best['campaign_name'], best['_dt'])

attr_by_cust = defaultdict(lambda: [0, 0.0])          # cid -> [归因订单数, 归因金额USD]
attr_by_campaign = defaultdict(lambda: [0, 0.0, 0])   # campaign_id -> [订单数, 金额, 末次点击次数]
unattr_win_orders = 0
unattr_win_amt = 0.0
for cid, ords in win_orders_by_cust.items():
    for o in ords:
        a = attribute_order(cid, o['date'])
        if a:
            attr_by_cust[cid][0] += 1
            attr_by_cust[cid][1] += o['pay_amount']
            attr_by_campaign[a[1]][0] += 1
            attr_by_campaign[a[1]][1] += o['pay_amount']
            attr_by_campaign[a[1]][2] += 1
        else:
            unattr_win_orders += 1
            unattr_win_amt += o['pay_amount']

# ============ 客户范围与轨迹汇总 ============
MAPPED_SET = set(W.AD_ID_MAP.keys())
ORDER_CUST_WIN = set(win_orders_by_cust.keys())
SCOPE = sorted(MAPPED_SET | ORDER_CUST_WIN)

def cust_touch_metrics(cid):
    evs = touch_by_cust.get(cid, [])
    imp = sum(1 for e in evs if e['event_type'] == 'impression')
    clk = sum(1 for e in evs if e['event_type'] == 'click')
    first = min((e['_dt'] for e in evs), default=None)
    last = max((e['_dt'] for e in evs), default=None)
    clicks = cust_clicks.get(cid, [])
    last_clk = clicks[-1] if clicks else None
    return imp, clk, first, last, last_clk

def cust_content_metrics(cid):
    evs = content_by_cust.get(cid, [])
    live = sum(1 for e in evs if e['source'] == 'TikTok LIVE')
    mail = sum(1 for e in evs if e['source'] == 'Email')
    live_types = Counter(e['event_type'] for e in evs if e['source'] == 'TikTok LIVE')
    mail_types = Counter(e['event_type'] for e in evs if e['source'] == 'Email')
    return live, mail, live_types, mail_types

ROWS = []
status_dist = Counter()
for cid in SCOPE:
    imp, clk, first_t, last_t, last_clk = cust_touch_metrics(cid)
    live_n, mail_n, lt, mt = cust_content_metrics(cid)
    ow = win_orders_by_cust.get(cid, [])
    ord_n = len(ow)
    ord_amt = round(sum(o['pay_amount'] for o in ow), 2)
    an, aa = attr_by_cust.get(cid, [0, 0.0])
    aa = round(aa, 2)
    has_touch = imp + clk > 0
    has_content = live_n + mail_n > 0
    if an >= 1:
        st = '归因转化客户'
    elif ord_n >= 1 and not has_touch and not has_content:
        st = '仅订单无营销触达'
    elif ord_n >= 1:
        st = '订单未归因客户'
    elif has_touch or has_content:
        st = '有营销触达无窗口订单'
    else:
        st = '无窗口内营销与订单记录'
    status_dist[st] += 1
    ROWS.append(dict(
        cust_id=cid, channel=CUST_CH[cid], country=CUST_CO[cid],
        mapped='是' if cid in MAPPED_SET else '否',
        imp=imp, clk=clk,
        ctr=(f'{clk / imp * 100:.2f}%' if imp > 0 else '—'),
        live_n=live_n, mail_n=mail_n, content_n=live_n + mail_n,
        live_types=dict(lt), mail_types=dict(mt),
        first_touch=first_t.isoformat(timespec='seconds') if first_t else '—',
        last_touch=last_t.isoformat(timespec='seconds') if last_t else '—',
        last_clk_time=last_clk['_dt'].isoformat(timespec='seconds') if last_clk else '—',
        last_clk_plat=last_clk['platform'] if last_clk else '—',
        last_clk_cmp=last_clk['campaign_name'] if last_clk else '—',
        attr_n=an, attr_amt=aa,
        ord_n=ord_n, ord_amt=ord_amt, status=st))

# campaign 维度补充：曝光/点击/CTR
camp_stat = defaultdict(lambda: [0, 0, 0])   # campaign_id -> [曝光, 点击, 触达客户数]
cust_camps = defaultdict(set)
for cid, evs in touch_by_cust.items():
    for e in evs:
        camp_stat[e['campaign_id']][0 if e['event_type'] == 'impression' else 1] += 1
        cust_camps[(e['campaign_id'], cid)]
for (cmp, cid) in cust_camps:
    camp_stat[cmp][2] += 1
plat_stat = defaultdict(lambda: [0, 0, 0])
for e in [x for evs in touch_by_cust.values() for x in evs]:
    plat_stat[e['platform']][0 if e['event_type'] == 'impression' else 1] += 1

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

# ---------- 附件01 CDP营销身份映射表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '营销身份映射'
hdr = ['客户ID', '身份类型', '平台/来源', '身份ID', '绑定来源', '绑定日期']
data = []
import zlib
def _h2(*a):
    return (zlib.crc32('|'.join(str(x) for x in a).encode()) % 9973) / 9973.0
PLAT_CN = {'Meta': 'Meta广告', 'TikTok Ads': 'TikTok广告', 'Google Ads': 'Google广告'}
for cid in sorted(W.AD_ID_MAP.keys()):
    for plat, uid in sorted(W.AD_ID_MAP[cid].items()):
        bd = '2025-06-15' if _h2(cid, uid) < 0.5 else '2025-09-20'
        data.append([cid, '广告平台ID', PLAT_CN[plat], uid, '投放平台API回传' if _h2(cid, uid, 'src') < 0.8 else '客服人工补录', bd])
    eh = email_hash(cid)
    bd = '2025-07-01' if _h2(cid, eh) < 0.5 else '2025-09-25'
    data.append([cid, '邮件哈希', 'Email(ESP)', eh, 'EDM系统导出', bd])
data.sort(key=lambda r: (r[0], r[1], r[3]))
style_sheet(ws, hdr, data, [10, 12, 14, 14, 16, 12],
            f'棉朵BloomBaby · CDP项目 · 附件01 营销身份映射表（{len(W.AD_ID_MAP)}名客户的广告平台ID与邮件哈希）',
            notes=['口径说明：①广告平台ID为Meta/TikTok/Google投放平台回传的用户标识（uid_hash）；②邮件哈希=ESP系统导出的email_hash（E_前缀+SHA1前8位大写）；③一个客户可有多个平台ID与1个邮件哈希；④映射表仅收录已绑定客户的身份ID，匿名/未识别ID不在表内；⑤绑定日期为首次识别日期。'])
wb.save(os.path.join(ATT, '附件01_CDP营销身份映射表.xlsx'))

# ---------- 附件02 广告触达明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '广告触达明细'
hdr = ['touch_id', 'touch_time', 'platform', 'campaign_id', 'campaign_name', 'event_type', 'uid_hash', 'customer_id_hint']
data = [[e['touch_id'], e['touch_time'], e['platform'], e['campaign_id'], e['campaign_name'],
         e['event_type'], e['uid_hash'], e['customer_id_hint']] for e in W.AD_TOUCHES]
style_sheet(ws, hdr, data, [13, 20, 12, 11, 20, 12, 13, 16],
            f'棉朵BloomBaby · 附件02 广告触达明细（投放平台导出{len(W.AD_TOUCHES)}条，原始未清洗）',
            notes=['口径说明：①touch_time为平台回传时间（ISO格式，存在少量格式异常与窗口外边缘数据，须按MK-02/03清洗）；②event_type=impression/click；③uid_hash为平台匿名ID，归属须按附件01映射表判定；④customer_id_hint为平台侧已回填客户ID，可能为空，仅作参考不作判定依据；⑤数据按上报时间排序导出，未做去重。'])
wb.save(os.path.join(ATT, '附件02_广告触达明细.xlsx'))

# ---------- 附件03 内容互动数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '内容互动'
hdr = ['event_id', 'event_time', 'source', 'event_type', 'ref_id', 'ref_name', 'uid_hash', 'customer_id_hint', 'value']
data = [[e['event_id'], e['event_time'], e['source'], e['event_type'], e['ref_id'], e['ref_name'],
         e['uid_hash'], e['customer_id_hint'], e['value']] for e in W.CONTENT_EVENTS]
style_sheet(ws, hdr, data, [13, 20, 12, 14, 10, 22, 14, 16, 7],
            f'棉朵BloomBaby · 附件03 内容互动数据（TikTok直播+EDM导出{len(W.CONTENT_EVENTS)}条，原始未清洗）',
            notes=['口径说明：①source=TikTok LIVE（uid_hash为TikTok广告uid）或Email（uid_hash为E_邮件哈希）；②event_type：直播=enter_live/comment/like/share/claim_coupon，邮件=open/click；③ref_id为直播场次/邮件活动ID；④customer_id_hint仅作参考，归属以附件01映射表为准；⑤存在窗口外边缘数据与秒级重复上报，须按MK-02/04清洗去重。'])
wb.save(os.path.join(ATT, '附件03_内容互动数据.xlsx'))

# ---------- 附件04 订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单ID', '客户ID', '下单日期', '渠道', '国家/站点', 'SKU编码', '一级类目', '数量', '商品金额USD', '优惠券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券']
data = [[o['order_id'], o['cust_id'], o['date'], o['channel'], o['country'], o['sku'], o['cat'],
         o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'], o['status'], o['coupon']]
        for o in D['orders']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 10, 11, 9, 7, 12, 14, 12, 10, 14],
            f'棉朵BloomBaby · 附件04 订单明细（{min(o["date"] for o in D["orders"])} ~ {max(o["date"] for o in D["orders"])}，全量{len(D["orders"])}笔）',
            notes=['口径说明：①金额单位USD（已按2025-10汇率折算）；②实付金额=商品金额−优惠券抵扣；③订单状态：已完成/已退款/退货中；④归因分析仅使用状态"已完成"且下单日期∈2025-07-15~10-31的订单；⑤下单日期为自然日粒度，无具体时分秒。'])
wb.save(os.path.join(ATT, '附件04_订单明细.xlsx'))

# ---------- 附件05 整合与归因规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整合规则'
hdr = ['规则编号', '规则名称', '判定/计算口径', '适用说明']
rules = [
 ['MK-00', '客户范围', '客户明细范围=附件01映射表全部客户（683名，有≥1个广告平台ID或邮件哈希）∪窗口内（2025-07-15~10-31）有"已完成"订单但不在映射表的客户（未接入营销ID，触达/互动指标记0）', '未接入营销ID的订单客户须保留并标注"是否接入营销ID=否"'],
 ['MK-01', '统计窗口', '广告触达、内容互动与订单归因的统计窗口=2025-07-15~2025-10-31（含端点）；归因观察窗与触达窗口一致', '窗口外数据不参与任何客户级聚合'],
 ['MK-02', '时间戳异常', 'touch_time/event_time无法解析为有效日期时间→计入"时间戳异常"，不参与去重/归属/聚合', '先清洗再去重再归属'],
 ['MK-03', '窗口外事件', '时间戳合法但落在2025-07-15~10-31之外→计入"窗口外事件"，不参与去重/归属/聚合', '含平台回传边缘数据'],
 ['MK-04', '事件去重', '广告触达：同一uid_hash+campaign_id+event_type按touch_time排序，间隔<60秒的后续事件视为重复仅保留首条（恰好60秒属正常间隔不剔除）；内容互动：同一uid_hash+source+event_type+ref_id同口径去重；去重在窗口过滤后、归属判定前执行', '平台重复上报与秒级重复曝光合并'],
 ['MK-05', '身份归属判定', 'uid_hash按前缀解析：M_/T_/G_+数字为广告平台uid查附件01"广告平台ID"；E_+8位十六进制为邮件哈希查附件01"邮件哈希"；E_ANON/T_A/M_A/G_A等匿名ID及表外ID→归入"未识别触达"桶不进客户明细；customer_id_hint仅作核对参考不作判定依据', '归属以附件01映射表为唯一依据'],
 ['MK-06', '末次点击归因', '对每笔窗口内"已完成"订单：取该客户在[下单日期−7天, 下单日期]内（自然日粒度，含两端）touch_time最晚的一条广告click事件作为归因触达，订单归因到该click的campaign_id与platform；无符合条件click→该订单计"自然流量/未归因"；一笔订单至多归因1个campaign；内容互动（含邮件click）不参与归因', '末次点击归因；7天回看窗'],
 ['MK-07', '触达指标口径', '曝光数/点击数=去重后归属到该客户的广告触达条数；CTR=点击数÷曝光数（分母=曝光数，无曝光记"—"）；首次/末次触达时间=该客户全部有效广告触达的最早/最晚touch_time；末次点击渠道/活动=该客户touch_time最晚click的platform/campaign_name', '指标均基于MK-04去重后数据'],
 ['MK-08', '内容互动指标口径', 'TikTok直播互动数=归属到该客户的source=TikTok LIVE事件数；邮件互动数=source=Email事件数；内容互动合计=两者之和；按event_type细分（enter_live/open/click/comment/like/share/claim_coupon）在交付物备注列示', '内容互动不计入广告CTR'],
 ['MK-09', '订单与归因指标口径', '窗口内订单数/金额=该客户下单日期∈窗口且状态="已完成"的笔数与实付金额合计；归因订单数/金额=按MK-06归因到该客户订单的笔数与实付金额合计；自然流量订单=窗口内已完成订单中未被归因的笔数', '订单金额单位USD'],
 ['MK-10', '整合状态判定', '按优先级互斥判定：①归因订单数≥1→"归因转化客户"；②窗口订单≥1且无广告触达且无内容互动→"仅订单无营销触达"；③窗口订单≥1且归因=0→"订单未归因客户"；④窗口订单=0且（有广告触达或有内容互动）→"有营销触达无窗口订单"；⑤其余→"无窗口内营销与订单记录"', '状态互斥且穷尽'],
 ['MK-11', '异常与未匹配口径', '未识别触达=MK-05③无法解析的广告触达与内容互动事件，按uid_hash聚合报告uid数/事件数；时间戳异常、窗口外、去重剔除分别按MK-02/03/04计数；匿名uid桶不进客户明细仅在异常表汇总', '异常明细须可回查到原始事件'],
]
style_sheet(ws, hdr, rules, [10, 20, 95, 32],
            '棉朵BloomBaby · CDP项目 · 附件05 整合与归因规则（MK-00~11）',
            notes=['说明：本规则为客户营销轨迹底表的唯一口径；处理顺序=MK-02/03时间清洗→MK-04去重→MK-05归属→MK-07/08聚合→MK-06归因→MK-10状态→MK-11异常汇总，不得跳步。归因在客户级去重后点击流上执行。'])
wb.save(os.path.join(ATT, '附件05_整合与归因规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户营销轨迹明细'
hdr = ['客户ID', '注册渠道', '国家', '是否接入营销ID', '曝光数', '点击数', 'CTR',
       'TikTok直播互动数', '邮件互动数', '内容互动合计',
       '首次触达时间', '末次触达时间', '末次点击时间', '末次点击渠道', '末次点击活动',
       '归因订单数', '归因订单金额USD', '窗口订单数', '窗口订单金额USD', '整合状态']
data = [[r['cust_id'], r['channel'], r['country'], r['mapped'], r['imp'], r['clk'], r['ctr'],
         r['live_n'], r['mail_n'], r['content_n'],
         r['first_touch'], r['last_touch'], r['last_clk_time'], r['last_clk_plat'], r['last_clk_cmp'],
         r['attr_n'], r['attr_amt'], r['ord_n'], r['ord_amt'], r['status']] for r in ROWS]
style_sheet(ws, hdr, data, [10, 20, 8, 12, 8, 8, 9, 13, 11, 12, 20, 20, 20, 12, 20, 10, 14, 10, 15, 16],
            f'棉朵BloomBaby · 全域客户营销行为轨迹表（窗口2025-07-15~10-31，客户范围={len(SCOPE)}名=映射表∪窗口内订单客户）',
            notes=['口径：全部指标按附件05 MK-00~11计算；触达/互动数为去重后归属到该客户的有效记录数；CTR=点击÷曝光；末次点击归因=下单日期前7天内最近广告click；内容互动不参与归因；"是否接入营销ID"=是否在附件01映射表中。'], freeze=4)

ws2 = wb.create_sheet('归因漏斗与活动分布')
hdr2 = ['统计维度', '维度值', '曝光数', '点击数', 'CTR', '归因订单数', '归因订单金额USD', '触达客户数']
data2 = []
for cmp in sorted(set(list(attr_by_campaign.keys()) + [c for c, s in camp_stat.items()])):
    cname = next((c[2] for c in W.CAMPAIGNS if c[0] == cmp), '—')
    plat = next((c[1] for c in W.CAMPAIGNS if c[0] == cmp), '—')
    s = camp_stat.get(cmp, [0, 0, 0]); a = attr_by_campaign.get(cmp, [0, 0.0, 0])
    ctr = f'{s[1] / s[0] * 100:.2f}%' if s[0] > 0 else '—'
    data2.append([f'campaign:{cmp}', f'{plat}|{cname}', s[0], s[1], ctr, a[0], round(a[1], 2), s[2]])
for plat in ['Meta', 'TikTok Ads', 'Google Ads']:
    s = plat_stat.get(plat, [0, 0, 0])
    an = sum(v[0] for k, v in attr_by_campaign.items() if next((c[1] for c in W.CAMPAIGNS if c[0] == k), '') == plat)
    aa = round(sum(v[1] for k, v in attr_by_campaign.items() if next((c[1] for c in W.CAMPAIGNS if c[0] == k), '') == plat), 2)
    ctr = f'{s[1] / s[0] * 100:.2f}%' if s[0] > 0 else '—'
    data2.append([f'platform:{plat}', '—', s[0], s[1], ctr, an, aa, '—'])
style_sheet(ws2, hdr2, data2, [16, 30, 10, 10, 9, 12, 16, 12],
            '棉朵BloomBaby · 广告活动归因分布（MK-06末次点击归因）')

ws3 = wb.create_sheet('整合状态分布')
hdr3 = ['统计项', '数值', '占比(分母=%d)' % len(SCOPE)]
data3 = []
for st in ['归因转化客户', '仅订单无营销触达', '订单未归因客户', '有营销触达无窗口订单', '无窗口内营销与订单记录']:
    n = status_dist.get(st, 0)
    data3.append([f'整合状态-{st}', n, f'{n}/{len(SCOPE)}={n / len(SCOPE) * 100:.1f}%'])
data3 += [
 ['广告触达原始条数(附件02)', t_raw, '—'],
 ['触达-时间戳异常(MK-02)', t_bad_ts, '—'],
 ['触达-窗口外(MK-03)', t_out_win, '—'],
 ['触达-去重剔除(MK-04)', t_dup_removed, '—'],
 ['触达-有效条数', len(touch_recs), '—'],
 ['触达-已归属客户', t_by_user, f'{t_by_user}/{len(touch_recs)}={t_by_user / len(touch_recs) * 100:.1f}%'],
 ['触达-未识别(异常桶)', t_unmatched, f'{t_unmatched}/{len(touch_recs)}={t_unmatched / len(touch_recs) * 100:.1f}%'],
 ['内容互动原始条数(附件03)', c_raw, '—'],
 ['内容-去重剔除(MK-04)', c_dup_removed, '—'],
 ['内容-窗口外(MK-03)', c_out_win, '—'],
 ['内容-时间戳异常(MK-02)', c_bad_ts, '—'],
 ['内容-有效条数', len(content_recs), '—'],
 ['内容-已归属客户', c_by_user, f'{c_by_user}/{len(content_recs)}={c_by_user / len(content_recs) * 100:.1f}%'],
 ['内容-未识别(异常桶)', c_unmatched, f'{c_unmatched}/{len(content_recs)}={c_unmatched / len(content_recs) * 100:.1f}%'],
 ['窗口内已完成订单总数', sum(len(v) for v in win_orders_by_cust.values()), '—'],
 ['其中归因订单数(MK-06)', sum(v[0] for v in attr_by_cust.values()), '—'],
 ['其中自然流量/未归因订单数', unattr_win_orders, f'{unattr_win_orders}/{sum(len(v) for v in win_orders_by_cust.values())}={unattr_win_orders / max(1, sum(len(v) for v in win_orders_by_cust.values())) * 100:.1f}%'],
 ['归因订单金额合计USD', round(sum(v[1] for v in attr_by_cust.values()), 2), '—'],
 ['未归因订单金额合计USD', round(unattr_win_amt, 2), '—'],
]
style_sheet(ws3, hdr3, data3, [40, 14, 26], '棉朵BloomBaby · 整合状态与归因漏斗汇总')

ws4 = wb.create_sheet('异常与未匹配')
hdr4 = ['异常类型', '数量', '说明']
data4 = [
 ['触达-时间戳格式异常(MK-02)', t_bad_ts, 'touch_time无法解析为日期时间，不参与任何聚合'],
 ['触达-窗口外事件(MK-03)', t_out_win, '合法时间戳但落在2025-07-15~10-31之外'],
 ['触达-重复事件剔除(MK-04)', t_dup_removed, '同uid_hash+campaign_id+event_type间隔<60秒的后续事件'],
 ['触达-未识别uid数', len(unmatched_uids), '无法在附件01映射表解析的uid_hash去重数'],
 ['触达-未识别事件数', t_unmatched, '归入未识别触达桶，不进客户明细'],
 ['内容-重复事件剔除(MK-04)', c_dup_removed, '同uid_hash+source+event_type+ref_id间隔<60秒的后续事件'],
 ['内容-窗口外事件(MK-03)', c_out_win, '合法时间戳但落在窗口之外'],
 ['内容-时间戳异常(MK-02)', c_bad_ts, 'event_time无法解析为日期时间'],
 ['内容-未识别uid数', len(c_unmatched_uids), '无法解析的uid_hash去重数（含匿名直播观众与匿名邮件）'],
 ['内容-未识别事件数', c_unmatched, '归入未识别桶，不进客户明细'],
]
style_sheet(ws4, hdr4, data4, [40, 12, 70], '棉朵BloomBaby · 异常与未匹配汇总（MK-11口径）')

ws5 = wb.create_sheet('口径说明')
notes5 = [
 '1. 统计窗口=2025-07-15~2025-10-31（含端点）；处理顺序=MK-02/03时间清洗→MK-04去重→MK-05归属→MK-07/08聚合→MK-06归因→MK-10状态→MK-11异常汇总。',
 '2. 有效触达/互动=时间戳合法+窗口内+去重后保留；uid_hash按前缀解析（广告平台ID/邮件哈希），仅附件01映射表为归属依据；customer_id_hint不作判定依据。',
 '3. 末次点击归因：对每笔窗口内"已完成"订单，取客户在[下单日期−7天,下单日期]内touch_time最晚的广告click，一单至多归因1个campaign；无click记自然流量/未归因；内容互动不参与归因。',
 '4. CTR=点击数÷曝光数（分母=曝光数）；曝光/点击均为去重后归属客户的广告触达条数；内容互动不计入CTR。',
 '5. 窗口内订单数/金额仅计状态"已完成"且下单日期在窗口内的订单；订单日期为自然日粒度；归因金额与未归因金额合计=窗口内已完成订单金额合计。',
 '6. 客户范围=附件01映射表客户∪窗口内已完成订单客户（MK-00）；未接入营销ID的订单客户触达/互动指标记0并标注"是否接入营销ID=否"；未识别触达/互动不进客户明细仅在异常表汇总；全部指标可由附件01-05独立复算。',
]
for i, n in enumerate(notes5, 1):
    ws5.cell(i, 1, n).alignment = WRAP
ws5.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '全域客户营销行为轨迹表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, status_dist=dict(status_dist), scope=len(SCOPE),
               mapped_count=len(MAPPED_SET), unmapped_count=len(SCOPE) - len(MAPPED_SET),
               t_raw=t_raw, t_bad_ts=t_bad_ts, t_out_win=t_out_win, t_dup_removed=t_dup_removed,
               t_valid=len(touch_recs), t_by_user=t_by_user, t_unmatched=t_unmatched,
               t_unmatched_uids=len(unmatched_uids),
               c_raw=c_raw, c_bad_ts=c_bad_ts, c_out_win=c_out_win, c_dup_removed=c_dup_removed,
               c_valid=len(content_recs), c_by_user=c_by_user, c_unmatched=c_unmatched,
               c_unmatched_uids=len(c_unmatched_uids),
               win_orders=sum(len(v) for v in win_orders_by_cust.values()),
               attr_orders=sum(v[0] for v in attr_by_cust.values()),
               attr_amt=round(sum(v[1] for v in attr_by_cust.values()), 2),
               unattr_orders=unattr_win_orders, unattr_amt=round(unattr_win_amt, 2),
               orders=len(D['orders']), mapping_rows=len(data),
               cust_with_touch=sum(1 for r in ROWS if r['imp'] + r['clk'] > 0),
               cust_with_content=sum(1 for r in ROWS if r['content_n'] > 0),
               cust_with_both=sum(1 for r in ROWS if r['imp'] + r['clk'] > 0 and r['content_n'] > 0),
               imp_total=sum(r['imp'] for r in ROWS), clk_total=sum(r['clk'] for r in ROWS),
               content_total=sum(r['content_n'] for r in ROWS),
               camp_attr={k: [v[0], round(v[1], 2), v[2]] for k, v in sorted(attr_by_campaign.items(), key=lambda x: -x[1][0])},
               camp_touch={k: v for k, v in camp_stat.items()},
               plat_attr={p: [sum(v[0] for k, v in attr_by_campaign.items() if next((c[1] for c in W.CAMPAIGNS if c[0] == k), '') == p),
                              round(sum(v[1] for k, v in attr_by_campaign.items() if next((c[1] for c in W.CAMPAIGNS if c[0] == k), '') == p), 2)] for p in ['Meta', 'TikTok Ads', 'Google Ads']},
               plat_touch={k: v for k, v in plat_stat.items()}),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('status:', dict(status_dist))
print('touch: raw', t_raw, 'bad', t_bad_ts, 'out', t_out_win, 'dup', t_dup_removed,
      'valid', len(touch_recs), 'resolved', t_by_user, 'unmatched', t_unmatched,
      'unmatched_uids', len(unmatched_uids))
print('content: raw', c_raw, 'bad', c_bad_ts, 'out', c_out_win, 'dup', c_dup_removed,
      'valid', len(content_recs), 'resolved', c_by_user, 'unmatched', c_unmatched,
      'unmatched_uids', len(c_unmatched_uids))
print('scope:', len(SCOPE), 'mapped:', len(MAPPED_SET), 'order_cust_win:', len(ORDER_CUST_WIN))
print('win_orders:', sum(len(v) for v in win_orders_by_cust.values()),
      'attr:', sum(v[0] for v in attr_by_cust.values()),
      'unattr:', unattr_win_orders)
