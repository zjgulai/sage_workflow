#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057887219519242 · 推荐搜索算法运营工作流/构建推荐特征集合
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，特征截面 T0=2025-10-31（北京时间）。
"""
import json, os, sys
from datetime import date, timedelta
import openpyxl
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave40_common as w

ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')

T0 = date(2025, 10, 31)
W30_S, W30_E = date(2025, 10, 2), T0      # 30d 窗口 [10-02,10-31] 共30天
W90_S, W90_E = date(2025, 8, 3), T0       # 90d 窗口 [08-03,10-31] 共90天（T0-89d）

customers, orders = w.gen_universe()
N = len(customers)
cids_sorted = sorted(customers.keys())

# ============ 0. 新品 SKU（仅存在于商品主数据，订单中从未出现） ============
NEW_SKU = 'XP-01'
SKU_MASTER = {}   # sku -> dict(name,cat1,cat2,price,weight)
for s, (nm, c1, c2, pr, kg) in w.SKU.items():
    SKU_MASTER[s] = dict(name=nm, cat1=c1, cat2=c2, price=pr, weight=kg)
SKU_MASTER[NEW_SKU] = dict(name='婴儿学步护膝套装', cat1='健康', cat2='防护',
                           price=15.9, weight=0.2)
SKUS = list(w.SKU.keys()) + [NEW_SKU]
assert NEW_SKU not in w.SKU

# 在售渠道：SKU 出现于哪些渠道的选品池（XP-01 不在任何池 → 未上架）
def sku_channels(s):
    return [ch for ch in w.CHANNELS if s in w.CH_SKU_POOL.get(ch, [])]

# ============ 1. 订单行展开（765行） ============
order_lines = []   # dict per line
for o in orders:
    for s, q in o['items']:
        order_lines.append(dict(oid=o['oid'], cid=o['cid'], dt=o['date'],
                                ch=o['ch'], status=o['status'],
                                order_amt=o['amt'], sku=s, qty=q,
                                line_amt=round(w.SKU_PRICE[s] * q, 2)))
assert len(order_lines) == 765, len(order_lines)
valid_lines = [l for l in order_lines if l['status'] == '完成']
refund_lines = [l for l in order_lines if l['status'] == '已退款']
assert len(valid_lines) + len(refund_lines) == len(order_lines)

# 订单→窗口归属（按订单日期）
def in_win(dt_s, ws, we):
    d = w._d(dt_s)
    return ws <= d <= we

orders_by_cid = defaultdict(list)
for o in orders:
    orders_by_cid[o['cid']].append(o)

# ============ 2. 用户特征（16个） ============
def user_features(cid):
    c = customers[cid]
    oc = orders_by_cid[cid]
    vorders = [o for o in oc if o['status'] == '完成']
    rorders = [o for o in oc if o['status'] == '已退款']
    # 窗口订单数（按订单去重）
    def ocnt(ws, we):
        return sum(1 for o in vorders if in_win(o['date'], ws, we))
    # 行金额（窗口内有效行）
    def gmv(ws, we):
        return round(sum(l['line_amt'] for l in valid_lines
                         if l['cid'] == cid and in_win(l['dt'], ws, we)), 2)
    # 全历史行级 SKU/类目统计
    vls = [l for l in valid_lines if l['cid'] == cid]
    distinct_sku = len({l['sku'] for l in vls})
    cat_qty = Counter()
    for l in vls:
        cat_qty[w.SKU_CAT1[l['sku']]] += l['qty']
    if cat_qty:
        top_cat = sorted(cat_qty.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
    else:
        top_cat = '无'
    chs = {o['ch'] for o in vorders}
    last_dt = max(w._d(o['date']) for o in vorders) if vorders else None
    n_all = len(vorders)
    gmv_all = gmv(date(1900, 1, 1), T0)
    avg_amt = round(gmv_all / n_all, 2) if n_all else 0.0
    return dict(
        u_reg_channel=c['reg_ch'], u_site=c['site'],
        u_tenure_days=(T0 - w._d(c['reg_date'])).days + 1,
        u_has_member=1 if c['member_id'] else 0,
        u_order_cnt_all=n_all, u_order_cnt_90d=ocnt(W90_S, W90_E),
        u_order_cnt_30d=ocnt(W30_S, W30_E),
        u_gmv_all=gmv_all, u_gmv_90d=gmv(W90_S, W90_E),
        u_avg_amt=avg_amt,
        u_repurchase_flag=1 if n_all >= 2 else 0,
        u_recency_days=(T0 - last_dt).days if last_dt else -1,
        u_distinct_sku=distinct_sku, u_top_cat1=top_cat,
        u_channel_cnt=len(chs), u_refund_cnt=len(rorders),
        _vorders=vorders, _cat_qty=cat_qty,
    )

U = {cid: user_features(cid) for cid in cids_sorted}

# ============ 3. 商品特征（13个，含新品XP-01） ============
def item_features(s):
    m = SKU_MASTER[s]
    vls = [l for l in valid_lines if l['sku'] == s]
    rls = [l for l in refund_lines if l['sku'] == s]
    v90 = [l for l in vls if in_win(l['dt'], W90_S, W90_E)]
    qty90 = sum(l['qty'] for l in v90)
    price = m['price']
    band = '低价带' if price < 20 else ('中价带' if price < 100 else '高价带')
    chs = sku_channels(s)
    return dict(
        i_name=m['name'], i_cat1=m['cat1'], i_cat2=m['cat2'],
        i_price=price, i_price_band=band, i_weight_kg=m['weight'],
        i_channel_cnt=len(chs), i_channels=' | '.join(chs) if chs else '—（未上架）',
        i_sale_lines_all=len(vls),
        i_qty_90d=qty90,
        i_gmv_90d=round(sum(l['line_amt'] for l in v90), 2),
        i_buyer_cnt_90d=len({l['cid'] for l in v90}),
        i_order_cnt_90d=len({l['oid'] for l in v90}),
        i_refund_qty=sum(l['qty'] for l in rls),
        i_cold90=1 if qty90 == 0 else 0,
    )

I = {s: item_features(s) for s in SKUS}

# ============ 4. 配对特征（12个，100×26=2600对） ============
# 预聚合 (cid,sku) -> 统计
pair_stat = defaultdict(lambda: dict(qty=0, amt=0.0, oids=set(), last=None, rqty=0))
for l in order_lines:
    k = (l['cid'], l['sku'])
    if l['status'] == '完成':
        pair_stat[k]['qty'] += l['qty']
        pair_stat[k]['amt'] += l['line_amt']
        pair_stat[k]['oids'].add(l['oid'])
        d = w._d(l['dt'])
        if pair_stat[k]['last'] is None or d > pair_stat[k]['last']:
            pair_stat[k]['last'] = d
    else:
        pair_stat[k]['rqty'] += l['qty']

pair_rows = []
for cid in cids_sorted:
    u = U[cid]
    # 用户类目件数（有效，全历史）
    cat_qty = u['_cat_qty']
    cat1_set = set(cat_qty.keys())
    for s in SKUS:
        it = I[s]
        ps = pair_stat.get((cid, s), dict(qty=0, amt=0.0, oids=set(), last=None, rqty=0))
        has_buy = 1 if ps['qty'] > 0 else 0
        last_days = (T0 - ps['last']).days if ps['last'] else -1
        cat1_qty = cat_qty.get(it['i_cat1'], 0)
        price_ratio = round(it['i_price'] / u['u_avg_amt'], 3) if u['u_avg_amt'] > 0 else -1
        pair_rows.append(dict(
            cid=cid, sku=s,
            p_has_buy=has_buy, p_buy_qty=ps['qty'],
            p_buy_amt=round(ps['amt'], 2), p_buy_cnt=len(ps['oids']),
            p_last_buy_days=last_days, p_refund_cnt=ps['rqty'],
            p_cat1_match=1 if (u['u_top_cat1'] != '无' and u['u_top_cat1'] == it['i_cat1']) else 0,
            p_cat1_qty=cat1_qty,
            p_channel_avail=1 if customers[cid]['reg_ch'] in sku_channels(s) else 0,
            p_price_ratio=price_ratio,
            p_price_diff=round(it['i_price'] - u['u_avg_amt'], 2),
            p_new_cat_flag=0 if it['i_cat1'] in cat1_set else 1,
        ))
assert len(pair_rows) == N * len(SKUS) == 2600

# ============ 5. 汇总统计（供 golden/spec） ============
phb = sum(1 for r in pair_rows if r['p_has_buy'] == 1)
only_refund_pairs = sorted([f"{cid}×{s}" for (cid, s), ps in pair_stat.items()
                            if ps['qty'] == 0 and ps['rqty'] > 0])
# 仅退款配对：pair_stat 里 qty==0 且 rqty>0 —— 但 pair_stat 只含出现过的对
u_dist = {
    'repurchase': sum(1 for u in U.values() if u['u_repurchase_flag'] == 1),
    'single_order': sum(1 for u in U.values() if u['u_order_cnt_all'] == 1),
    'zero_90d': sum(1 for u in U.values() if u['u_order_cnt_90d'] == 0),
    'has_member': sum(1 for u in U.values() if u['u_has_member'] == 1),
    'top_cat_tie': 0,
}
# top_cat 平票客户数（按件数并列第一）
tie_cnt = 0
for cid in cids_sorted:
    cc = U[cid]['_cat_qty']
    if not cc:
        continue
    top = max(cc.values())
    if sum(1 for v in cc.values() if v == top) > 1:
        tie_cnt += 1
u_dist['top_cat_tie'] = tie_cnt
# 窗口边界订单：90d首日=2025-08-03（前一日08-02无订单）；30d首日=2025-10-02（前一日10-01有2单）
b90_in = [o['oid'] for o in orders if o['date'] == '2025-08-03' and o['status'] == '完成']
b90_out = [o['oid'] for o in orders if o['date'] == '2025-08-02' and o['status'] == '完成']
b30_in = [o['oid'] for o in orders if o['date'] == '2025-10-02' and o['status'] == '完成']
b30_out = [o['oid'] for o in orders if o['date'] == '2025-10-01' and o['status'] == '完成']
# 抽样校验对（供 golden 引用）
samples = []
for cid, s in [('CU-007', 'MB-300'), ('CU-001', 'BB-1000'), ('CU-048', 'TK-100'),
               ('CU-002', 'XP-01'), ('CU-060', 'CM-50')]:
    r = next(x for x in pair_rows if x['cid'] == cid and x['sku'] == s)
    samples.append(r)
summary = dict(
    T0=str(T0), W30=[str(W30_S), str(W30_E)], W90=[str(W90_S), str(W90_E)],
    n_customers=N, n_skus=len(SKUS), n_order_lines=len(order_lines),
    n_valid_lines=len(valid_lines), n_refund_lines=len(refund_lines),
    n_valid_orders=sum(1 for o in orders if o['status'] == '完成'),
    n_refund_orders=sum(1 for o in orders if o['status'] == '已退款'),
    n_pairs=len(pair_rows), n_has_buy=phb,
    u_feature_cnt=16, i_feature_cnt=14, p_feature_cnt=12, total_features=42,
    u_dist=u_dist, only_refund_pairs=only_refund_pairs,
    b90_in=b90_in, b90_out=b90_out, b30_in=b30_in, b30_out=b30_out,
    i_zero90=[s for s in SKUS if I[s]['i_qty_90d'] == 0],
    i_cold=[s for s in SKUS if I[s]['i_cold90'] == 1],
    samples=samples,
    top_users=sorted(((u['u_order_cnt_all'], cid) for cid, u in U.items()), reverse=True)[:5],
)
print(json.dumps(summary, ensure_ascii=False, indent=1, default=str))
json.dump(dict(customers=customers, orders=orders, order_lines=order_lines,
               SKU_MASTER=SKU_MASTER, U={k: {kk: vv for kk, vv in v.items() if not kk.startswith('_')}
                                        for k, v in U.items()},
               I=I, pair_rows=pair_rows, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 6. 写出 attachments ============
# 附件01 SKU商品主数据
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商品主数据'
hdr = ['SKU编码', '商品名称', '一级类目', '二级类目', '零售价USD', '重量kg', '在售渠道数', '在售渠道']
data = [[s, SKU_MASTER[s]['name'], SKU_MASTER[s]['cat1'], SKU_MASTER[s]['cat2'],
         SKU_MASTER[s]['price'], SKU_MASTER[s]['weight'],
         len(sku_channels(s)), ' | '.join(sku_channels(s)) if sku_channels(s) else '—（未上架）']
        for s in SKUS]
w.style_sheet(ws, hdr, data, [10, 22, 10, 12, 11, 9, 11, 60],
    '棉朵BloomBaby · 推荐特征工程 · 附件01 SKU商品主数据（26个SKU，含1个未上架新品XP-01）',
    notes=['口径说明：①零售价为美元目录价，特征计算的行金额=零售价×数量；②在售渠道=该SKU出现在公司选品池的渠道，XP-01未上架故为0；③价格带划分见附件04 FT-006。'])
wb.save(os.path.join(ATT, '附件01_SKU商品主数据.xlsx'))

# 附件02 订单行明细
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单行明细'
hdr = ['订单号', '客户ID', '下单日期', '下单渠道', '订单状态', '订单金额USD(参考)', 'SKU编码', '购买数量', '目录行金额USD']
data = [[l['oid'], l['cid'], l['dt'], l['ch'], l['status'], l['order_amt'],
         l['sku'], l['qty'], l['line_amt']] for l in order_lines]
w.style_sheet(ws, hdr, data, [10, 9, 12, 15, 9, 14, 10, 9, 14],
    '棉朵BloomBaby · 推荐特征工程 · 附件02 订单行明细（2024-12~2025-10，765行）',
    notes=['口径说明：①一单多SKU拆为多行；②订单金额USD为订单级实付（含±3%促销/运费浮动），仅作参考不参与特征计算；③目录行金额USD=附件01零售价×购买数量，为特征计算的权威金额口径；④订单状态=完成/已退款，退款行仅用于退款类特征。'])
wb.save(os.path.join(ATT, '附件02_订单行明细.xlsx'))

# 附件03 客户主数据
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户ID', '注册渠道', '站点', '注册日期', '会员ID', '设备ID', 'TikTok openID', '联系人']
data = []
for cid in cids_sorted:
    c = customers[cid]
    data.append([cid, c['reg_ch'], c['site'], c['reg_date'],
                 c['member_id'] or '—', c['device_id'], c['open_id'] or '—',
                 c['contact'] or '—'])
w.style_sheet(ws, hdr, data, [9, 15, 10, 12, 10, 12, 12, 20],
    '棉朵BloomBaby · 推荐特征工程 · 附件03 客户主数据（100名客户）',
    notes=['口径说明：①站点由注册渠道映射（Amazon系→US/DE/UK、TikTok→US/UK、Mercado Libre→MX、独立站→US/EU、天猫/京东→CN-跨境、线下→CN）；②会员ID/openID缺失记"—"，u_has_member按会员ID是否存在判定；③注册日期用于u_tenure_days计算。'])
wb.save(os.path.join(ATT, '附件03_客户主数据.xlsx'))

# 附件04 推荐特征工程规则
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '特征工程规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
    ['FT-001', '特征截面与时间锚点', '特征截面T0=2025-10-31（北京时间，含当日）；全部特征仅可使用≤T0的订单与主数据，禁止使用T0之后任何数据'],
    ['FT-002', '时间窗口定义', '30d窗口=[2025-10-02,2025-10-31]共30个自然日（含首尾）；90d窗口=[2025-08-03,2025-10-31]共90个自然日（含首尾，T0-89d）；全历史=全部≤T0的有效记录；窗口边界含当日（2025-08-03计入90d、2025-08-02不计；2025-10-02计入30d、2025-10-01不计）'],
    ['FT-003', '有效订单口径', '订单状态=完成计入全部正向特征（销量/GMV/购买/订单数/类目/渠道）；订单状态=已退款不计入正向特征，仅计入u_refund_cnt/i_refund_qty/p_refund_cnt三个退款特征'],
    ['FT-004', '金额口径', '所有金额特征按目录行金额=附件01零售价×购买数量计算；附件02订单金额USD列（含±3%浮动）仅作参考、不参与任何特征计算'],
    ['FT-005', '用户特征层(u_)', '16个用户特征：注册渠道/站点/注册天数/会员标识/全历史·90d·30d有效订单数/全历史·90d行金额/客单价/复购标记/最近购买距T0天数/差异SKU数/TOP1类目/渠道数/退款单数，定义见交付物特征字典'],
    ['FT-006', '商品特征层(i_)', '14个商品特征：名称/两级类目/零售价/价格带（<20低价带、20~99.99中价带、≥100高价带）/重量/在售渠道数/全历史有效行数/90d销量件数/90d行金额/90d购买客户数/90d订单数/全历史退款件数/90d冷启动标记，定义见交付物特征字典'],
    ['FT-007', '配对特征层(p_)与配对范围', '12个配对特征：是否购买/累计件数/累计金额/订单数/最近购买距T0天数/退款件数/TOP1类目匹配/类目累计件数/渠道可售/价格比/价格差/新类目标记；配对范围=全部100名在册客户×全部26个SKU=2,600对（含未上架新品XP-01），生产环境可按候选集裁剪但口径不变'],
    ['FT-008', '缺失值与哨兵值', 'p_last_buy_days未购买→-1；u_recency_days无有效订单→-1（本数据无此情况）；u_top_cat1无购买→"无"；u_avg_amt=0时p_price_ratio→-1、p_price_diff按公式仍计算；i_*销售类特征无销量→0（非NULL）；p_new_cat_flag未购该类目→1'],
    ['FT-009', '标签泄漏防控', '①特征只用≤T0数据；②标签（如未来30天是否复购）不进入本特征集合；③退款单不计正向特征防止"假装买过"（仅退款购买的配对p_has_buy=0但p_refund_cnt>0）；④训练集与线上打分使用同一口径'],
    ['FT-010', '确定性与平票规则', 'u_top_cat1按有效购买件数降序、平票取一级类目名升序（确定性）；所有比率保留规定小数位；同一输入重复计算结果必须一致'],
    ['FT-011', '冷启动与新品处理', 'XP-01为未上架新品：i_sale_lines_all/i_qty_90d/i_gmv_90d/i_buyer_cnt_90d/i_order_cnt_90d/i_refund_qty全为0、i_cold90=1、i_channel_cnt=0；其全部2,600→100对配对特征中p_channel_avail=0、购买类特征全0、p_last_buy_days=-1'],
    ['FT-012', '训练/服务一致性', '特征定义以本规则与特征字典为唯一口径；离线训练与线上打分必须使用同一窗口、同一有效订单口径、同一缺失值策略，禁止口径漂移'],
]
w.style_sheet(ws, hdr, rules, [10, 20, 110],
    '棉朵BloomBaby · 推荐特征工程 · 附件04 推荐特征工程规则（FT-001~012，v1.0）',
    notes=['说明：①本规则集为推荐特征集合的官方口径；②配对特征计算依赖附件01~03，用户/商品特征可独立复算。'])
ws2 = wb.create_sheet('边界案例与数据说明')
hdr2 = ['案例编号', '案例描述', '影响的特征', '正确处理']
cases = [
    ['BC-01', '6个客户×SKU配对仅有退款购买（如CU-007×MB-300：唯一购买BO-0133已退款）', 'p_has_buy/p_buy_qty/p_buy_amt/p_buy_cnt/p_last_buy_days应全为0/-1，p_refund_cnt>0', '按FT-003退款不计正向特征——这是检验口径的关键边界'],
    ['BC-02', 'XP-01未上架新品：订单中从未出现', 'i_*销售类全0、i_cold90=1、i_channel_cnt=0；其配对p_channel_avail全0', '按FT-011冷启动处理，不得虚构销量'],
    ['BC-03', '25名客户90d窗口内0笔有效订单（如CU-003末单2025-05-14）', 'u_order_cnt_90d=0、u_gmv_90d=0、u_recency_days偏大', '窗口边界含当日：2025-08-03计入、2025-08-02不计'],
    ['BC-04', 'CU-048订单BO-0301(2025-08-03)与CU-060订单BO-0391(2025-10-02)分别落在90d/30d窗口首日', 'u_order_cnt_90d/u_order_cnt_30d计入该两单', '窗口边界含当日，首日订单必须计入'],
    ['BC-05', '28名客户一级类目购买件数并列第一（如CU-065家居5=出行5）', 'u_top_cat1须按FT-010平票规则取类目名升序者', '不确定性会导致p_cat1_match等配对特征漂移'],
    ['BC-06', 'CU注册日期最晚2025-10-27（距T0仅5天）', 'u_tenure_days=5、30d订单数可能仅1笔', '新客特征按实际天数计算，不补全历史'],
    ['BC-07', '9名客户仅1笔有效订单', 'u_repurchase_flag=0、u_avg_amt=该单行金额', '复购标记按≥2笔判定'],
    ['BC-08', '订单金额USD列含±3%浮动，与行金额合计不一致', '若误用订单金额列会导致u_gmv/i_gmv/p_buy_amt全部偏差', '按FT-004一律用目录行金额'],
]
w.style_sheet(ws2, hdr2, cases, [10, 55, 40, 45],
    '棉朵BloomBaby · 推荐特征工程 · 附件04 边界案例与数据说明（BC-01~08）',
    notes=['说明：①本清单为特征工程已知边界案例，正确处理结果可在交付物中验证；②BC-01/BC-08是最易出错的口径陷阱。'])
wb.save(os.path.join(ATT, '附件04_推荐特征工程规则.xlsx'))

# ============ 7. deliverable ============
wb = openpyxl.Workbook()
# Sheet1 特征字典
ws = wb.active; ws.title = '特征字典'
hdr = ['特征ID', '所属层', '特征名', '数据来源', '时间窗口', '计算口径', '缺失值/边界处理', '备注']
fd_rows = [
 # 用户层 16
 ['U-01','用户','注册渠道','附件03客户主数据','静态','注册渠道原值','—','分组特征'],
 ['U-02','用户','站点','附件03客户主数据','静态','注册渠道映射站点','—','US/DE/UK/MX/US-EU/CN-跨境/CN'],
 ['U-03','用户','注册天数u_tenure_days','附件03注册日期','截至T0','(T0-注册日期).days+1含首尾','—','新客天数短'],
 ['U-04','用户','会员标识u_has_member','附件03会员ID','静态','会员ID存在→1否则0','—',''],
 ['U-05','用户','全历史有效订单数u_order_cnt_all','附件02','全历史','状态=完成的不同订单数','—','按订单去重非行数'],
 ['U-06','用户','90d有效订单数u_order_cnt_90d','附件02','[08-04,10-31]','同上窗口过滤','—','边界含当日'],
 ['U-07','用户','30d有效订单数u_order_cnt_30d','附件02','[10-02,10-31]','同上窗口过滤','—',''],
 ['U-08','用户','全历史行金额u_gmv_all','附件02×01','全历史','Σ目录行金额(有效)','—','不用订单金额列'],
 ['U-09','用户','90d行金额u_gmv_90d','附件02×01','[08-04,10-31]','同上','—',''],
 ['U-10','用户','客单价u_avg_amt','附件02×01','全历史','u_gmv_all÷u_order_cnt_all','订单数=0→0','本数据无0订单客户'],
 ['U-11','用户','复购标记u_repurchase_flag','附件02','全历史','有效订单数≥2→1','—','9人=0'],
 ['U-12','用户','最近购买距T0天数u_recency_days','附件02','全历史','(T0-最近有效订单日).days','无有效订单→-1',''],
 ['U-13','用户','差异SKU数u_distinct_sku','附件02','全历史','购买过的不同SKU数(有效)','—',''],
 ['U-14','用户','TOP1类目u_top_cat1','附件02×01','全历史','按购买件数降序，平票类目名升序','无购买→"无"','28人存在平票'],
 ['U-15','用户','购买渠道数u_channel_cnt','附件02','全历史','有效订单覆盖的不同渠道数','—',''],
 ['U-16','用户','退款订单数u_refund_cnt','附件02','全历史','状态=已退款的订单数','—','不计入正向特征'],
 # 商品层 13
 ['I-01','商品','商品名称i_name','附件01','静态','主数据名称','—',''],
 ['I-02','商品','一级类目i_cat1','附件01','静态','主数据','—','7个一级类目'],
 ['I-03','商品','二级类目i_cat2','附件01','静态','主数据','—',''],
 ['I-04','商品','零售价i_price','附件01','静态','目录价USD','—',''],
 ['I-05','商品','价格带i_price_band','附件01','静态','<20低价带/20~99.99中价带/≥100高价带','—','FT-006'],
 ['I-06','商品','重量i_weight_kg','附件01','静态','主数据kg','—',''],
 ['I-07','商品','在售渠道数i_channel_cnt','附件01','静态','选品池覆盖渠道数','未上架→0','XP-01=0'],
 ['I-08','商品','全历史有效行数i_sale_lines_all','附件02','全历史','该SKU有效订单行数','无→0',''],
 ['I-09','商品','90d销量i_qty_90d','附件02','[08-04,10-31]','Σ购买数量(有效)','无→0',''],
 ['I-10','商品','90d行金额i_gmv_90d','附件02×01','[08-04,10-31]','Σ目录行金额(有效)','无→0',''],
 ['I-11','商品','90d购买客户数i_buyer_cnt_90d','附件02','[08-04,10-31]','distinct客户ID(有效)','无→0',''],
 ['I-12','商品','90d订单数i_order_cnt_90d','附件02','[08-04,10-31]','distinct订单号(有效)','无→0',''],
 ['I-13','商品','退款件数i_refund_qty','附件02','全历史','该SKU退款行Σ数量','无→0','不计入正向销量'],
 ['I-14','商品','冷启动标记i_cold90','附件02','90d','90d销量件数=0→1','—','XP-01=1'],
 # 配对层 12
 ['P-01','配对','是否购买p_has_buy','附件02','全历史','该用户购买过该SKU(有效)→1','未购→0','仅退款购买仍=0'],
 ['P-02','配对','累计购买件数p_buy_qty','附件02','全历史','Σ数量(有效)','未购→0',''],
 ['P-03','配对','累计行金额p_buy_amt','附件02×01','全历史','Σ目录行金额(有效)','未购→0',''],
 ['P-04','配对','购买订单数p_buy_cnt','附件02','全历史','含该SKU的distinct订单数(有效)','未购→0',''],
 ['P-05','配对','最近购买距T0天数p_last_buy_days','附件02','全历史','(T0-最近购买日).days','未购→-1','哨兵值'],
 ['P-06','配对','退款件数p_refund_cnt','附件02','全历史','该用户该SKU退款行Σ数量','无→0',''],
 ['P-07','配对','TOP1类目匹配p_cat1_match','U-14×I-02','静态','用户TOP1类目=商品类目→1','TOP1=无→0',''],
 ['P-08','配对','类目累计件数p_cat1_qty','附件02×01','全历史','用户在该商品一级类目下Σ数量(有效)','无→0',''],
 ['P-09','配对','渠道可售p_channel_avail','附件01×03','静态','商品在售渠道含用户注册渠道→1','未上架→0','XP-01全0'],
 ['P-10','配对','价格比p_price_ratio','I-04×U-10','静态','i_price÷u_avg_amt保留3位','u_avg_amt=0→-1',''],
 ['P-11','配对','价格差p_price_diff','I-04×U-10','静态','i_price-u_avg_amt保留2位','—',''],
 ['P-12','配对','新类目标记p_new_cat_flag','附件02×01','全历史','用户未购该商品一级类目→1','—','探索特征'],
]
w.style_sheet(ws, hdr, fd_rows, [9, 8, 22, 16, 14, 52, 26, 30],
    '棉朵BloomBaby · 推荐特征集合 · 特征字典（42个特征：用户16+商品14+配对12）',
    notes=['口径说明：①全部特征口径以附件04 FT-001~012为准；②时间窗口均含首尾自然日；③配对特征按2,600个用户×商品对逐一计算。'])
# Sheet2 用户特征明细
ws2 = wb.create_sheet('用户特征明细')
hdr2 = ['客户ID', '注册渠道', '站点', '注册天数', '会员标识', '订单数-全历史', '订单数-90d', '订单数-30d',
        '行金额-全历史', '行金额-90d', '客单价', '复购标记', '最近购买距T0天数', '差异SKU数',
        'TOP1类目', '渠道数', '退款单数']
udata = [[cid, U[cid]['u_reg_channel'], U[cid]['u_site'], U[cid]['u_tenure_days'],
          U[cid]['u_has_member'], U[cid]['u_order_cnt_all'], U[cid]['u_order_cnt_90d'],
          U[cid]['u_order_cnt_30d'], U[cid]['u_gmv_all'], U[cid]['u_gmv_90d'],
          U[cid]['u_avg_amt'], U[cid]['u_repurchase_flag'], U[cid]['u_recency_days'],
          U[cid]['u_distinct_sku'], U[cid]['u_top_cat1'], U[cid]['u_channel_cnt'],
          U[cid]['u_refund_cnt']] for cid in cids_sorted]
w.style_sheet(ws2, hdr2, udata, [9, 14, 10, 9, 9, 11, 10, 10, 12, 11, 9, 9, 12, 10, 10, 8, 9],
    '棉朵BloomBaby · 推荐特征集合 · 用户特征明细（100名客户×16特征，截面T0=2025-10-31）',
    notes=['口径说明：①订单数=状态=完成的distinct订单数；②行金额=Σ目录行金额；③最近购买距T0天数以2025-10-31为基准；④TOP1类目按购买件数降序、平票类目名升序。'])
# Sheet3 商品特征明细
ws3 = wb.create_sheet('商品特征明细')
hdr3 = ['SKU编码', '商品名称', '一级类目', '二级类目', '零售价USD', '价格带', '重量kg', '在售渠道数',
        '在售渠道', '全历史有效行数', '90d销量件数', '90d行金额', '90d购买客户数', '90d订单数', '全历史退款件数', '90d冷启动标记']
idata = [[s, I[s]['i_name'], I[s]['i_cat1'], I[s]['i_cat2'], I[s]['i_price'], I[s]['i_price_band'],
          I[s]['i_weight_kg'], I[s]['i_channel_cnt'], I[s]['i_channels'], I[s]['i_sale_lines_all'],
          I[s]['i_qty_90d'], I[s]['i_gmv_90d'], I[s]['i_buyer_cnt_90d'], I[s]['i_order_cnt_90d'],
          I[s]['i_refund_qty'], I[s]['i_cold90']] for s in SKUS]
w.style_sheet(ws3, hdr3, idata, [10, 20, 10, 12, 10, 10, 9, 11, 55, 12, 11, 11, 12, 10, 12, 12],
    '棉朵BloomBaby · 推荐特征集合 · 商品特征明细（26个SKU×14特征，含未上架新品XP-01）',
    notes=['口径说明：①90d窗口=[2025-08-03,2025-10-31]共90个自然日（含首尾）；②销量/金额仅计状态=完成订单；③冷启动标记=90d销量为0→1；④XP-01未上架故渠道数=0、销售指标全0。'])
# Sheet4 配对特征明细
ws4 = wb.create_sheet('配对特征明细')
hdr4 = ['客户ID', 'SKU编码', '是否购买', '累计购买件数', '累计行金额', '购买订单数', '最近购买距T0天数',
        '退款件数', 'TOP1类目匹配', '类目累计件数', '渠道可售', '价格比', '价格差', '新类目标记']
pdata = [[r['cid'], r['sku'], r['p_has_buy'], r['p_buy_qty'], r['p_buy_amt'], r['p_buy_cnt'],
         r['p_last_buy_days'], r['p_refund_cnt'], r['p_cat1_match'], r['p_cat1_qty'],
         r['p_channel_avail'], r['p_price_ratio'], r['p_price_diff'], r['p_new_cat_flag']]
        for r in pair_rows]
w.style_sheet(ws4, hdr4, pdata, [9, 10, 9, 11, 11, 10, 12, 9, 11, 11, 9, 9, 9, 10],
    '棉朵BloomBaby · 推荐特征集合 · 用户-商品配对特征明细（100客户×26SKU=2,600对×12特征）',
    notes=['口径说明：①配对范围=全部在册客户×全部SKU（含未上架XP-01）；②是否购买/累计类仅计有效订单，退款件数单列；③最近购买距T0天数未购买=-1；④价格比=SKU零售价÷用户客单价。'])
# Sheet5 口径与校验
ws5 = wb.create_sheet('口径与校验')
hdr5 = ['项目', '数值/说明']
orow = [
    ['特征截面T0', '2025-10-31（含当日）；30d=[10-02,10-31]共30天、90d=[08-03,10-31]共90天（T0-89d），窗口均含首尾'],
    ['数据规模', f"客户{N}人、SKU{len(SKUS)}个（含新品XP-01）、订单{len(orders)}笔（有效{summary['n_valid_orders']}/退款{summary['n_refund_orders']}）、订单行{len(order_lines)}行、配对{len(pair_rows)}对"],
    ['特征总数', '42个：用户层16+商品层14+配对层12，见特征字典'],
    ['正向购买配对数', f"p_has_buy=1的配对{summary['n_has_buy']}对（占2,600对的{summary['n_has_buy']/2600*100:.1f}%）"],
    ['仅退款配对', f"{len(only_refund_pairs)}对：{', '.join(only_refund_pairs)}——p_has_buy=0但p_refund_cnt>0，检验FT-003退款口径"],
    ['90d冷启动SKU', f"{summary['i_zero90']}（i_qty_90d=0，i_cold90=1）"],
    ['用户分布校验', f"复购客户{u_dist['repurchase']}人、单订单客户{u_dist['single_order']}人、90d零订单客户{u_dist['zero_90d']}人、TOP1类目平票客户{u_dist['top_cat_tie']}人"],
    ['窗口边界校验', f"90d首日2025-08-03有效订单{len(b90_in)}笔计入、前一日2025-08-02有效订单{len(b90_out)}笔不计；30d首日2025-10-02有效订单{len(b30_in)}笔计入、前一日2025-10-01有效订单{len(b30_out)}笔不计"],
    ['泄漏防控自查', '全部特征仅用≤T0数据；退款单不计正向特征；无标签字段混入；训练/服务同口径（FT-009/012）'],
    ['金额口径自查', '全部金额特征用目录行金额=零售价×数量；订单金额USD列未参与计算（FT-004）'],
]
w.style_sheet(ws5, hdr5, orow, [18, 110],
    '棉朵BloomBaby · 推荐特征集合 · 口径与校验说明',
    notes=['说明：本页汇总特征集合的关键口径与可复算校验锚点。'])
wb.save(os.path.join(DEL, '2025年11月推荐特征集合.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
print(' del:', os.listdir(DEL))
