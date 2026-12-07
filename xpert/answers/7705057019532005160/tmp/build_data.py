#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057019532005160 · 客户分层与画像工作流/整合客户行为数据
生成 attachments(6份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，行为窗口2025-09-01~2025-10-31（北京时间）。
"""
import json, os, sys, random
from datetime import date, datetime, timedelta
import openpyxl
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave40_common as w

ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')

W_START = date(2025, 9, 1)
W_END = date(2025, 10, 31)
rng = random.Random(77050115)

customers, orders = w.gen_universe()
N = len(customers)

# ============ 1. ID 映射（附件05） ============
# 冲突注入：3对客户共享 open_id（账号共享）；2个客户共享 device_id
cids_sorted = sorted(customers)
open_id_cust = [cid for cid in cids_sorted if customers[cid]['open_id']]
dev_conflict_pair = cids_sorted[10:12]   # CU-011, CU-012 共享 DEV-CF01
tt_conflict_pairs = [(open_id_cust[i], open_id_cust[i + 1]) for i in range(0, 6, 2)]
# tt_conflict_pairs: 3对 -> TT-CF01/02/03

mapping = {}   # cid -> dict(ids)
id2cid = defaultdict(set)  # 标识值 -> {cid}
for cid in cids_sorted:
    c = customers[cid]
    idx = int(cid[3:])
    phone = f'+86-138-{idx:04d}-{idx*7 % 10000:04d}' if idx % 2 == 0 else ''
    mid = c['member_id'] or ''
    did = 'DEV-CF01' if cid in dev_conflict_pair else c['device_id']
    oid_ = c['open_id'] or ''
    mapping[cid] = dict(member_id=mid, device_id=did, open_id=oid_,
                        email=c['contact'] or '', phone=phone)
# 应用 TikTok 冲突：3对共享 TT-CF0x
for k, (a, b) in enumerate(tt_conflict_pairs, 1):
    shared = f'TT-CF{k:02d}'
    for cid in (a, b):
        mapping[cid]['open_id'] = shared
# 订单对照（全量448单）
order_map = {o['oid']: (o['cid'], o['date'], o['ch'], o['amt']) for o in orders}

# id -> cids 反查（冲突检测用）
for cid, m in mapping.items():
    for k in ('member_id', 'device_id', 'open_id', 'email', 'phone'):
        v = m[k]
        if v:
            id2cid[(k, v)].add(cid)

def resolve(id_type, val):
    """返回 'conflict' / cid / None"""
    s = id2cid.get((id_type, val), set())
    if len(s) > 1:
        return 'conflict'
    if len(s) == 1:
        return next(iter(s))
    return None

# ============ 2. 生成独立站埋点事件 ============
WEB_TYPES = ['商品浏览', '搜索', '加购', '收藏']
WEB_W = [55, 15, 18, 12]
# SKU 浏览权重：耗材/纸尿裤高频，大件低频
SKU_W = {}
for s in w.SKU:
    cat = w.SKU_CAT1[s]
    SKU_W[s] = {'消耗品': 30, '喂养': 16, '家居': 12, '洗护': 14, '玩具': 14,
                '出行': 8, '健康': 6}.get(cat, 10)

def cust_activity(cid):
    """按订单数与近期活跃度给行为量级 1~14"""
    oc = w.cust_orders(orders, cid)
    if not oc:
        return 1
    n = len(oc)
    last = max(w._d(o['date']) for o in oc)
    days = (w.BASE_DATE - last).days
    base = min(14, max(1, round(n * 1.6 + max(0, 30 - days) * 0.15)))
    return base

web_events = []   # dicts
eid = 0
WEB_DT0 = datetime(2025, 9, 1, 0, 0)
for cid in cids_sorted:
    m = mapping[cid]
    n_ev = cust_activity(cid)
    for _ in range(n_ev):
        eid += 1
        etype = rng.choices(WEB_TYPES, weights=WEB_W)[0]
        sku = rng.choices(list(w.SKU), weights=[SKU_W[s] for s in w.SKU])[0]
        # 用户标识：有会员ID的60%用会员ID，其余用设备ID
        if m['member_id'] and rng.random() < 0.6:
            utype, ukey = '会员ID', m['member_id']
        else:
            utype, ukey = '设备ID', m['device_id']
        dt = WEB_DT0 + timedelta(days=rng.randint(0, 60), hours=rng.randint(8, 22),
                                 minutes=rng.randint(0, 59))
        web_events.append(dict(eid=f'WEV-{eid:05d}', utype=utype, ukey=ukey,
                               etype=etype, sku=sku, dt=dt, src='独立站', flag=''))
# 匿名访客 10 个设备ID
for i in range(1, 11):
    for _ in range(rng.randint(6, 9)):
        eid += 1
        etype = rng.choices(WEB_TYPES, weights=WEB_W)[0]
        sku = rng.choices(list(w.SKU), weights=[SKU_W[s] for s in w.SKU])[0]
        dt = WEB_DT0 + timedelta(days=rng.randint(0, 60), hours=rng.randint(8, 22),
                                 minutes=rng.randint(0, 59))
        web_events.append(dict(eid=f'WEV-{eid:05d}', utype='设备ID', ukey=f'DEV-V{i:02d}',
                               etype=etype, sku=sku, dt=dt, src='独立站', flag=''))
# 去重注入：3对重复（同用户/类型/SKU/同日不同时刻）
dup_src = [e for e in web_events if e['ukey'] in id2cid and '会员ID' not in e['ukey'] or True]
dup_pick = rng.sample([e for e in web_events if e['ukey'].startswith('DEV-') or e['ukey'].startswith('MBR-')], 3)
for e in dup_pick:
    eid += 1
    web_events.append(dict(eid=f'WEV-{eid:05d}', utype=e['utype'], ukey=e['ukey'],
                           etype=e['etype'], sku=e['sku'],
                           dt=e['dt'] + timedelta(hours=rng.randint(1, 6)),
                           src='独立站', flag=''))
# 窗口外与测试事件
for dt_s, flag in [('2025-08-30 10:00', ''), ('2025-11-02 15:00', ''), ('2025-10-15 12:00', '测试数据')]:
    eid += 1
    web_events.append(dict(eid=f'WEV-{eid:05d}', utype='设备ID', ukey='DEV-V01',
                           etype='商品浏览', sku='NB-DB01',
                           dt=datetime.fromisoformat(dt_s), src='独立站', flag=flag))
web_events.sort(key=lambda e: e['dt'])

# ============ 3. TikTok Shop 行为事件（UTC时间戳） ============
TT_TYPES = ['直播间观看', '商品点击', '直播下单', '关注主播']
TT_W = [50, 30, 12, 8]
tt_events = []
eid = 0
tt_start_utc = datetime(2025, 8, 31, 16, 0)   # = 北京 09-01 00:00
tt_end_utc = datetime(2025, 10, 31, 16, 0)    # = 北京 11-01 00:00

def tt_user_events(cid, n_ev):
    """为有 open_id 的客户生成事件；冲突 open_id 的事件也生成（匹配时判冲突）"""
    global eid
    m = mapping[cid]
    oid = m['open_id']
    if not oid:
        return
    nick = f'用户{cid[3:]}'
    for _ in range(n_ev):
        eid += 1
        etype = rng.choices(TT_TYPES, weights=TT_W)[0]
        sku = rng.choices(list(w.SKU), weights=[SKU_W[s] for s in w.SKU])[0]
        secs = rng.randint(0, int((tt_end_utc - tt_start_utc).total_seconds()))
        dt_utc = tt_start_utc + timedelta(seconds=secs)
        tt_events.append(dict(eid=f'TEV-{eid:05d}', open_id=oid, nick=nick,
                              etype=etype, sku=sku, dt_utc=dt_utc, src='TikTok Shop', flag=''))

for cid in cids_sorted:
    if mapping[cid]['open_id']:
        tt_user_events(cid, cust_activity(cid) // 2 + 1)
# 匿名 TikTok 用户（昵称+open_id）
anon_nicks = ['奶粉研究所小雨', '二宝妈妈Vivi', '母婴好物分享官', '早产儿妈妈小鹿',
              '双胞胎日记', '辅食记录员', '新生儿爸爸Leo', '进口纸尿裤测评']
for i, nick in enumerate(anon_nicks, 1):
    for _ in range(rng.randint(7, 11)):
        eid += 1
        etype = rng.choices(TT_TYPES, weights=TT_W)[0]
        sku = rng.choices(list(w.SKU), weights=[SKU_W[s] for s in w.SKU])[0]
        secs = rng.randint(0, int((tt_end_utc - tt_start_utc).total_seconds()))
        dt_utc = tt_start_utc + timedelta(seconds=secs)
        tt_events.append(dict(eid=f'TEV-{eid:05d}', open_id=f'TT-ANON-{i:02d}', nick=nick,
                              etype=etype, sku=sku, dt_utc=dt_utc, src='TikTok Shop', flag=''))
# 去重注入：4对（同open_id/类型/SKU/同UTC日）
dup_pick = rng.sample([e for e in tt_events if e['open_id'].startswith('TT-') and 'ANON' not in e['open_id']], 4)
for e in dup_pick:
    eid += 1
    tt_events.append(dict(eid=f'TEV-{eid:05d}', open_id=e['open_id'], nick=e['nick'],
                          etype=e['etype'], sku=e['sku'],
                          dt_utc=e['dt_utc'] + timedelta(hours=rng.randint(1, 5)),
                          src='TikTok Shop', flag=''))
# UTC 换算后越界事件（UTC 2025-11-01 18:00 -> 北京 11-02）
eid += 1
tt_events.append(dict(eid=f'TEV-{eid:05d}', open_id='TT-ANON-01', nick=anon_nicks[0],
                      etype='商品点击', sku='FW-80', dt_utc=datetime(2025, 11, 1, 18, 0),
                      src='TikTok Shop', flag=''))
tt_events.sort(key=lambda e: e['dt_utc'])

# ============ 4. 客服会话 ============
SVC_TYPES = ['订单咨询', '物流查询', '退换货', '产品咨询', '发票/保修']
svc_events = []
eid = 0
contact_pool = [(cid, mapping[cid]['email'], mapping[cid]['phone'])
                for cid in cids_sorted if mapping[cid]['email'] or mapping[cid]['phone']]
rng.shuffle(contact_pool)
email_pool = [(cid, em, ph) for cid, em, ph in contact_pool if em]
phone_pool = [(cid, em, ph) for cid, em, ph in contact_pool if ph]
# 30条邮箱精确、5条邮箱大写变体、4条手机号、4条未映射联系方式
svc_plan = []
for cid, em, ph in email_pool[:30]:
    svc_plan.append((cid, em, 'email'))
for cid, em, ph in email_pool[30:35]:
    svc_plan.append((cid, em.upper(), 'email'))   # 大写变体
for cid, em, ph in phone_pool[:4]:
    svc_plan.append((cid, ph, 'phone'))
unmapped_contacts = ['vip_buyer_88@qq.com', 'mom_of_three@gmail.com',
                     'newparent2025@163.com', 'twins_mama@outlook.com']
for em in unmapped_contacts:
    svc_plan.append((None, em, 'email'))
rng.shuffle(svc_plan)
for i, (cid, contact, kind) in enumerate(svc_plan, 1):
    eid += 1
    dt = WEB_DT0 + timedelta(days=rng.randint(0, 60), hours=rng.randint(9, 21),
                             minutes=rng.randint(0, 59))
    ch = customers[cid]['reg_ch'] if cid else rng.choice(w.CHANNELS)
    svc_events.append(dict(eid=f'SVC-{eid:04d}', contact=contact, kind=kind,
                           etype=rng.choice(SVC_TYPES), dt=dt, ch=ch))
svc_events.sort(key=lambda e: e['dt'])

# ============ 5. 商品评论 ============
rev_events = []
eid = 0
NICKS = ['爱他美妈妈', '小宝的成长日记', '奶瓶控小A', '纸尿裤测评员', '二胎老母亲',
         '早产宝妈', '辅食机重度用户', '美国代购小王', '德国留学妈妈', '双胞胎奶爸']
REV_TAGS = ['好评-质量好', '好评-物流快', '中评-一般', '差评-质量问题', '提问-使用咨询', '好评-回购']
# 18条有效订单号、7条无订单号、10条无效订单号
valid_oids = [o['oid'] for o in orders if W_START <= w._d(o['date']) <= W_END]
rng.shuffle(valid_oids)
oid_iter = iter(valid_oids)
for i in range(35):
    eid += 1
    dt = WEB_DT0 + timedelta(days=rng.randint(0, 60), hours=rng.randint(8, 20))
    sku = rng.choice(list(w.SKU))
    nick = rng.choice(NICKS)
    tag = rng.choice(REV_TAGS)
    ch = rng.choice(['Amazon US', 'Amazon DE', '独立站', 'TikTok Shop US', 'Mercado Libre', '天猫国际'])
    if i < 18:
        try:
            oid = next(oid_iter)
        except StopIteration:
            oid = ''
    elif i < 25:
        oid = ''
    else:
        oid = f'BO-9{rng.randint(100, 999)}'
    rev_events.append(dict(eid=f'REV-{eid:04d}', nick=nick, sku=sku, dt=dt,
                           oid=oid, tag=tag, ch=ch))
rev_events.sort(key=lambda e: e['dt'])

# ============ 6. 匹配与聚合 ============
def bj_date(dt):
    return dt.date()

def match_web(e):
    """独立站事件：会员ID/设备ID -> cid/conflict/None；先做窗口外与测试剔除"""
    if e['flag'] == '测试数据' or not (W_START <= bj_date(e['dt']) <= W_END):
        return 'excluded'
    # 去重键: (utype,ukey,etype,sku,date)
    return e

def match_tt(e):
    """TikTok: UTC+8 -> 北京日期；窗口外剔除"""
    dt_bj = e['dt_utc'] + timedelta(hours=8)
    if not (W_START <= dt_bj.date() <= W_END):
        return 'excluded', None
    return 'ok', dt_bj

# ---- 独立站：先剔除（窗口外/测试），再去重，再匹配 ----
web_rows = []
web_stats = Counter()
seen_web = set()
for e in web_events:
    if e['flag'] == '测试数据' or not (W_START <= e['dt'].date() <= W_END):
        web_stats['excluded'] += 1
        continue
    dkey = (e['utype'], e['ukey'], e['etype'], e['sku'], e['dt'].date())
    if dkey in seen_web:
        web_stats['dedup_removed'] += 1
        continue
    seen_web.add(dkey)
    idt = 'member_id' if e['utype'] == '会员ID' else 'device_id'
    r = resolve(idt, e['ukey'])
    web_stats['valid'] += 1
    if r == 'conflict':
        web_stats['conflict'] += 1
    elif r is None:
        web_stats['unidentified'] += 1
    else:
        web_stats['matched'] += 1
    web_rows.append(dict(e, cid=r if r not in ('conflict', None) else '',
                         match=('conflict' if r == 'conflict' else ('ok' if r else 'unidentified')),
                         bdate=e['dt'].date()))

# ---- TikTok：UTC+8换算，窗口外剔除，去重，匹配 ----
tt_rows = []
tt_stats = Counter()
seen_tt = set()
for e in tt_events:
    st, dt_bj = match_tt(e)
    if st == 'excluded':
        tt_stats['excluded'] += 1
        continue
    dkey = (e['open_id'], e['etype'], e['sku'], dt_bj.date())
    if dkey in seen_tt:
        tt_stats['dedup_removed'] += 1
        continue
    seen_tt.add(dkey)
    r = resolve('open_id', e['open_id'])
    tt_stats['valid'] += 1
    if r == 'conflict':
        tt_stats['conflict'] += 1
    elif r is None:
        tt_stats['unidentified'] += 1
    else:
        tt_stats['matched'] += 1
    tt_rows.append(dict(e, cid=r if r not in ('conflict', None) else '',
                        match=('conflict' if r == 'conflict' else ('ok' if r else 'unidentified')),
                        bdate=dt_bj.date()))

# ---- 客服会话：邮箱/手机规范化匹配 ----
svc_rows = []
svc_stats = Counter()
for e in svc_events:
    if not (W_START <= e['dt'].date() <= W_END):
        svc_stats['excluded'] += 1
        continue
    key = e['contact'].strip().lower()
    r = resolve('email', key) if e['kind'] == 'email' else resolve('phone', key)
    # phone 存的是 +86-138-...，会话联系方式可能带空格/横线差异——规范化去非数字比较
    if e['kind'] == 'phone':
        digits = ''.join(ch for ch in e['contact'] if ch.isdigit())
        # 反查所有phone的数字
        found = None
        for cid, m in mapping.items():
            if m['phone'] and ''.join(ch for ch in m['phone'] if ch.isdigit()) == digits:
                found = cid
                break
        # 冲突不太可能（手机号唯一），直接赋值
        r = found
    svc_stats['valid'] += 1
    if r == 'conflict':
        svc_stats['conflict'] += 1
    elif r is None:
        svc_stats['unidentified'] += 1
    else:
        svc_stats['matched'] += 1
    svc_rows.append(dict(e, cid=r if r not in ('conflict', None) else '',
                         match=('conflict' if r == 'conflict' else ('ok' if r else 'unidentified')),
                         bdate=e['dt'].date()))

# ---- 评论：有效订单号 -> cid ----
rev_rows = []
rev_stats = Counter()
for e in rev_events:
    if not (W_START <= e['dt'].date() <= W_END):
        rev_stats['excluded'] += 1
        continue
    svc_stats  # noqa
    oid = e['oid'].strip()
    r = None
    if oid and oid in order_map:
        r = order_map[oid][0]
    rev_stats['valid'] += 1
    if r is None:
        rev_stats['unidentified'] += 1
    else:
        rev_stats['matched'] += 1
    rev_rows.append(dict(e, cid=r or '',
                         match='ok' if r else 'unidentified',
                         bdate=e['dt'].date()))

# ============ 7. 客户级聚合 ============
agg = {cid: dict(web_browse=0, web_search=0, web_addcart=0, web_fav=0,
                 tt_watch=0, tt_click=0, tt_order=0, tt_follow=0,
                 svc=0, rev=0, cat_count=Counter(), last=None, srcs=set())
       for cid in cids_sorted}
web_map_t = {'商品浏览': 'web_browse', '搜索': 'web_search', '加购': 'web_addcart', '收藏': 'web_fav'}
tt_map_t = {'直播间观看': 'tt_watch', '商品点击': 'tt_click', '直播下单': 'tt_order', '关注主播': 'tt_follow'}
for e in web_rows:
    if e['match'] != 'ok':
        continue
    cid = e['cid']
    agg[cid][web_map_t[e['etype']]] += 1
    if e['etype'] in ('商品浏览', '收藏', '加购'):
        agg[cid]['cat_count'][w.SKU_CAT1[e['sku']]] += 1
    agg[cid]['srcs'].add('独立站')
    if agg[cid]['last'] is None or e['bdate'] > agg[cid]['last']:
        agg[cid]['last'] = e['bdate']
for e in tt_rows:
    if e['match'] != 'ok':
        continue
    cid = e['cid']
    agg[cid][tt_map_t[e['etype']]] += 1
    if e['etype'] in ('商品点击', '直播下单'):
        agg[cid]['cat_count'][w.SKU_CAT1[e['sku']]] += 1
    agg[cid]['srcs'].add('TikTok Shop')
    if agg[cid]['last'] is None or e['bdate'] > agg[cid]['last']:
        agg[cid]['last'] = e['bdate']
for e in svc_rows:
    if e['match'] != 'ok':
        continue
    cid = e['cid']
    agg[cid]['svc'] += 1
    agg[cid]['srcs'].add('客服会话')
    if agg[cid]['last'] is None or e['bdate'] > agg[cid]['last']:
        agg[cid]['last'] = e['bdate']
for e in rev_rows:
    if e['match'] != 'ok':
        continue
    cid = e['cid']
    agg[cid]['rev'] += 1
    agg[cid]['srcs'].add('商品评论')
    if agg[cid]['last'] is None or e['bdate'] > agg[cid]['last']:
        agg[cid]['last'] = e['bdate']

def top_cat(cc):
    if not cc:
        return '—'
    # 按事件数降序，平票按类目名升序（确定性）
    return sorted(cc.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]

cust_rows = []
for cid in cids_sorted:
    m = mapping[cid]
    a = agg[cid]
    total_bh = (a['web_browse'] + a['web_search'] + a['web_addcart'] + a['web_fav'] +
                a['tt_watch'] + a['tt_click'] + a['tt_order'] + a['tt_follow'] +
                a['svc'] + a['rev'])
    cust_rows.append(dict(cid=cid, reg_ch=customers[cid]['reg_ch'],
                          has_member=bool(m['member_id']), has_device=bool(m['device_id']),
                          has_open=bool(m['open_id']), has_contact=bool(m['email'] or m['phone']),
                          web_browse=a['web_browse'], web_search=a['web_search'],
                          web_addcart=a['web_addcart'], web_fav=a['web_fav'],
                          tt_watch=a['tt_watch'], tt_click=a['tt_click'],
                          tt_order=a['tt_order'], tt_follow=a['tt_follow'],
                          svc=a['svc'], rev=a['rev'],
                          n_src=len(a['srcs']), top_cat=top_cat(a['cat_count']),
                          last=str(a['last']) if a['last'] else '',
                          total_bh=total_bh))
with_bh = [r for r in cust_rows if r['total_bh'] > 0]

# 未识别访客聚合
unid_web = Counter(e['ukey'] for e in web_rows if e['match'] == 'unidentified')
unid_tt = Counter(e['open_id'] for e in tt_rows if e['match'] == 'unidentified')
unid_svc = Counter(e['contact'] for e in svc_rows if e['match'] == 'unidentified')
unid_rev = sum(1 for e in rev_rows if e['match'] == 'unidentified')
conflict_ids = Counter()
for e in web_rows + tt_rows + svc_rows:
    if e['match'] == 'conflict':
        conflict_ids[e.get('ukey') or e.get('open_id') or e.get('contact')] += 1

total_events = (web_stats['valid'] + tt_stats['valid'] + svc_stats['valid'] + rev_stats['valid'])
total_matched = (web_stats['matched'] + tt_stats['matched'] + svc_stats['matched'] + rev_stats['matched'])
total_unid = (web_stats['unidentified'] + tt_stats['unidentified'] +
              svc_stats['unidentified'] + rev_stats['unidentified'])
total_conflict = (web_stats['conflict'] + tt_stats['conflict'] + svc_stats['conflict'])
total_dedup = web_stats['dedup_removed'] + tt_stats['dedup_removed']
total_excluded = web_stats['excluded'] + tt_stats['excluded'] + svc_stats['excluded'] + rev_stats['excluded']

summary = dict(
    N=N, window=[str(W_START), str(W_END)],
    web=dict(stats=dict(web_stats), raw=len(web_events)),
    tt=dict(stats=dict(tt_stats), raw=len(tt_events)),
    svc=dict(stats=dict(svc_stats), raw=len(svc_events)),
    rev=dict(stats=dict(rev_stats), raw=len(rev_events)),
    total_events=total_events, total_matched=total_matched, total_unid=total_unid,
    total_conflict=total_conflict, total_dedup=total_dedup, total_excluded=total_excluded,
    match_rate=round(total_matched / total_events * 100, 1),
    cust_with_bh=len(with_bh), cust_no_bh=N - len(with_bh),
    unid_web_top=unid_web.most_common(5), unid_tt_top=unid_tt.most_common(5),
    unid_svc=list(unid_svc), unid_rev=unid_rev,
    conflict_detail={k: v for k, v in conflict_ids.items()},
    src_dist=Counter(r['n_src'] for r in cust_rows),
    top_cat_dist=Counter(r['top_cat'] for r in cust_rows if r['top_cat'] != '—'),
    sample_rows=cust_rows[:5],
)
print(json.dumps(summary, ensure_ascii=False, indent=1, default=str))
json.dump(dict(customers=customers, orders=orders, mapping=mapping,
               web_rows=[{k: (str(v) if isinstance(v, (date, datetime)) else v) for k, v in e.items()} for e in web_rows],
               tt_rows=[{k: (str(v) if isinstance(v, (date, datetime)) else v) for k, v in e.items()} for e in tt_rows],
               svc_rows=[{k: (str(v) if isinstance(v, (date, datetime)) else v) for k, v in e.items()} for e in svc_rows],
               rev_rows=[{k: (str(v) if isinstance(v, (date, datetime)) else v) for k, v in e.items()} for e in rev_rows],
               cust_rows=cust_rows, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 8. 写出 attachments + deliverables ============
def fdt(x):
    return x.strftime('%Y-%m-%d %H:%M') if isinstance(x, datetime) else str(x)

# 附件01 独立站行为日志
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为日志'
hdr = ['事件ID', '用户标识类型', '用户标识', '事件类型', 'SKU编码', '事件时间(北京时间)', '数据标记']
data = [[e['eid'], e['utype'], e['ukey'], e['etype'], e['sku'], fdt(e['dt']), e['flag'] or '正常']
        for e in web_events]
w.style_sheet(ws, hdr, data, [11, 10, 14, 10, 10, 18, 10],
    '棉朵BloomBaby · 客户行为数据整合 · 附件01 独立站埋点行为日志（2025-09-01~10-31）',
    notes=['口径说明：①时间为北京时间；②用户标识=会员ID或设备ID；③数据标记=测试数据的事件按整合规则BD-008剔除；④日志含窗口外事件（2025-08-30/2025-11-02）用于检验窗口过滤。'])
wb.save(os.path.join(ATT, '附件01_独立站行为日志.xlsx'))

# 附件02 TikTok Shop 行为日志
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为日志'
hdr = ['事件ID', '用户openID', '用户昵称', '事件类型', 'SKU编码', '事件时间(UTC)', '数据标记']
data = [[e['eid'], e['open_id'], e['nick'], e['etype'], e['sku'], fdt(e['dt_utc']), e['flag'] or '正常']
        for e in tt_events]
w.style_sheet(ws, hdr, data, [11, 14, 18, 12, 10, 18, 10],
    '棉朵BloomBaby · 客户行为数据整合 · 附件02 TikTok Shop行为日志（UTC时间戳）',
    notes=['口径说明：①时间为UTC原始时间戳，须+8小时换算为北京时间后按自然日归窗（BD-002）；②用户以openID+昵称标识；③含1条UTC 2025-11-01 18:00事件，换算后落在窗口外。'])
wb.save(os.path.join(ATT, '附件02_TikTokShop行为日志.xlsx'))

# 附件03 客服会话记录
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客服会话'
hdr = ['会话ID', '联系方式', '联系方式类型', '问题类型', '来源渠道', '开始时间(北京时间)']
data = [[e['eid'], e['contact'], '邮箱' if e['kind'] == 'email' else '手机号',
         e['etype'], e['ch'], fdt(e['dt'])] for e in svc_events]
w.style_sheet(ws, hdr, data, [11, 30, 10, 12, 16, 18],
    '棉朵BloomBaby · 客户行为数据整合 · 附件03 客服会话记录（2025-09-01~10-31）',
    notes=['口径说明：①联系方式含邮箱与手机号两种，匹配前按BD-009规范化（小写/去空格）；②来源渠道为客户发起咨询的渠道；③会话与订单无直接关联，经联系方式匹配客户。'])
wb.save(os.path.join(ATT, '附件03_客服会话记录.xlsx'))

# 附件04 商品评论数据
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商品评论'
hdr = ['评论ID', '用户昵称', 'SKU编码', '评论日期', '关联订单号', '内容标签', '来源渠道']
data = [[e['eid'], e['nick'], e['sku'], str(e['dt'].date()), e['oid'] or '—', e['tag'], e['ch']]
        for e in rev_events]
w.style_sheet(ws, hdr, data, [11, 18, 10, 12, 12, 16, 16],
    '棉朵BloomBaby · 客户行为数据整合 · 附件04 商品评论数据（2025-09-01~10-31）',
    notes=['口径说明：①关联订单号为空或无效的评论无法匹配客户（BD-010）；②昵称不作为匹配键；③评论日期为北京时间自然日。'])
wb.save(os.path.join(ATT, '附件04_商品评论数据.xlsx'))

# 附件05 ID映射表（2 sheets）
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'ID映射'
hdr = ['客户ID', '会员ID', '设备ID', 'TikTok openID', '联系邮箱', '联系手机号']
data = []
for cid in cids_sorted:
    m = mapping[cid]
    data.append([cid, m['member_id'], m['device_id'], m['open_id'], m['email'], m['phone']])
w.style_sheet(ws, hdr, data, [10, 10, 12, 12, 22, 18],
    '棉朵BloomBaby · 客户行为数据整合 · 附件05 客户ID映射表（CDP身份图谱导出，基准日2025-11-01）',
    notes=['口径说明：①本表为CDP身份图谱的权威映射：客户ID↔会员ID/设备ID/openID/邮箱/手机号；②同一标识值出现在多个客户ID下属数据冲突，按BD-005处理；③设备ID/会员ID缺失为空。'])
ws2 = wb.create_sheet('订单对照')
hdr2 = ['订单号', '客户ID', '下单日期', '下单渠道', '金额(USD)']
data2 = [[o['oid'], o['cid'], o['date'], o['ch'], o['amt']] for o in orders]
w.style_sheet(ws2, hdr2, data2, [10, 10, 12, 16, 10],
    '棉朵BloomBaby · 客户行为数据整合 · 附件05 订单号-客户ID对照（全量448单）',
    notes=['口径说明：①商品评论经关联订单号匹配客户时使用本对照表；②金额USD口径。'])
wb.save(os.path.join(ATT, '附件05_客户ID映射表.xlsx'))

# 附件06 整合规则与数据质量说明
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整合规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
    ['BD-001', '统计窗口', '行为统计窗口=2025-09-01~2025-10-31（含首尾，北京时间自然日）；窗口外事件整体剔除'],
    ['BD-002', '时间口径', '独立站/客服/评论时间已是北京时间；TikTok日志为UTC，须+8小时换算后按自然日归窗'],
    ['BD-003', 'ID匹配优先级', '会员ID→设备ID→openID→联系方式（邮箱/手机号）→订单号（仅评论）；每事件单一标识按对应通道匹配'],
    ['BD-004', '匹配权威', '以附件05 ID映射表为唯一权威映射；客户可有多个标识，跨标识事件归并到同一客户ID'],
    ['BD-005', '冲突处理', '同一标识值在映射表指向多个客户ID时，该标识下全部事件判为"冲突"，不归属任何客户，单独计数'],
    ['BD-006', '去重规则', '同一来源、同一用户标识、同一事件类型、同一SKU、同一自然日的事件仅保留1条（时间最早者）；跨来源不去重'],
    ['BD-007', '未识别处理', '无法匹配到客户ID的事件归入"未识别访客"，按匿名标识聚合统计，不得强行归属'],
    ['BD-008', '剔除规则', '换算后落在窗口外的事件、数据标记=测试数据的事件，整体剔除不计入任何统计'],
    ['BD-009', '联系方式规范化', '邮箱统一转小写并去首尾空格后匹配；手机号按数字序列规范化后匹配'],
    ['BD-010', '评论归属', '商品评论仅当关联订单号在附件05订单对照内时经订单归属客户；昵称不作为匹配键，无订单号或订单号无效的评论计入未识别'],
]
w.style_sheet(ws, hdr, rules, [10, 20, 110],
    '棉朵BloomBaby · 客户行为数据整合 · 附件06 行为数据整合规则（v1.0）',
    notes=['说明：①本规则集为CDP行为数据整合的官方口径；②匹配率=已匹配事件÷有效事件（剔除与去重后）。'])
ws2 = wb.create_sheet('数据质量问题清单')
hdr2 = ['问题编号', '问题描述', '影响范围', '处理方式']
qrows = [
    ['Q1', '10个匿名设备ID（DEV-V01~V10）与8个匿名TikTok用户（TT-ANON-01~08+昵称）不在ID映射表内', '独立站74条+TikTok79条事件', '按BD-007归入未识别访客，不强行归属'],
    ['Q2', '3个TikTok openID（TT-CF01/02/03）与1个设备ID（DEV-CF01）在映射表指向多个客户ID', 'TikTok 27条+独立站13条事件', '按BD-005判冲突，不归属任何客户'],
    ['Q3', '客服会话中5条邮箱为大写变体（如U007@EXAMPLE.COM）', '5条会话', '按BD-009小写规范化后正常匹配'],
    ['Q4', '独立站2条事件时间戳越界（2025-08-30/2025-11-02）+1条测试数据标记；TikTok 1条UTC换算后越界', '共4条事件', '按BD-008整体剔除'],
    ['Q5', '独立站3对+TikTok 4对重复上报事件（同用户/类型/SKU/同日）', '共7条冗余', '按BD-006去重仅保留1条'],
    ['Q6', '商品评论35条中17条无有效订单号（空号/无效单号BO-9xxx）', '17条评论', '按BD-010计入未识别'],
]
w.style_sheet(ws2, hdr2, qrows, [10, 60, 30, 50],
    '棉朵BloomBaby · 客户行为数据整合 · 附件06 数据质量问题清单（已知噪声定性）',
    notes=['说明：①本清单为数据团队已知的数据质量问题定性，供整合规则对齐；②各问题的处理结果可在交付报告的匹配统计中验证。'])
wb.save(os.path.join(ATT, '附件06_行为数据整合规则与数据质量说明.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 客户行为汇总（按行为总数降序）
ws = wb.active; ws.title = '客户行为汇总'
hdr = ['客户ID', '注册渠道', '会员ID', '设备ID', 'openID', '联系方式', '网页浏览', '网页搜索',
       '网页加购', '网页收藏', '直播观看', '商品点击', '直播下单', '关注主播', '客服会话',
       '有效评论', '行为渠道数', '兴趣类目TOP1', '最近行为日期', '窗口行为总数']
wb2_data = sorted(cust_rows, key=lambda r: (-r['total_bh'], r['cid']))
data = []
for r in wb2_data:
    m = mapping[r['cid']]
    data.append([r['cid'], r['reg_ch'], '有' if r['has_member'] else '—',
                 '有' if r['has_device'] else '—', '有' if r['has_open'] else '—',
                 '有' if r['has_contact'] else '—',
                 r['web_browse'], r['web_search'], r['web_addcart'], r['web_fav'],
                 r['tt_watch'], r['tt_click'], r['tt_order'], r['tt_follow'],
                 r['svc'], r['rev'], r['n_src'], r['top_cat'], r['last'] or '—', r['total_bh']])
w.style_sheet(ws, hdr, data, [9, 15, 8, 8, 8, 10, 8, 8, 8, 8, 8, 8, 8, 8, 9, 8, 10, 12, 12, 11],
    '棉朵BloomBaby · 客户行为整合报告 · 客户行为汇总（窗口2025-09-01~10-31，按行为总数降序）',
    notes=['口径说明：①全部事件按附件06 BD-001~010规则匹配归属；②行为渠道数=有≥1条已匹配事件的来源数（独立站/TikTok Shop/客服会话/商品评论，最多4）；③兴趣类目TOP1按商品浏览+收藏+加购+商品点击+直播下单事件的SKU一级类目计数，平票取类目名升序；④无行为事件客户各项为0。'])
# Sheet2 匹配与质量统计
ws2 = wb.create_sheet('匹配与质量统计')
hdr2 = ['来源', '原始事件数', '剔除数', '去重剔除', '有效事件', '已匹配', '冲突', '未识别', '匹配率(%)']
def rate(m, v):
    return round(m / v * 100, 1) if v else 0
srows = [
    ['独立站埋点', len(web_events), web_stats['excluded'], web_stats['dedup_removed'],
     web_stats['valid'], web_stats['matched'], web_stats['conflict'], web_stats['unidentified'],
     rate(web_stats['matched'], web_stats['valid'])],
    ['TikTok Shop', len(tt_events), tt_stats['excluded'], tt_stats['dedup_removed'],
     tt_stats['valid'], tt_stats['matched'], tt_stats['conflict'], tt_stats['unidentified'],
     rate(tt_stats['matched'], tt_stats['valid'])],
    ['客服会话', len(svc_events), svc_stats['excluded'], 0,
     svc_stats['valid'], svc_stats['matched'], svc_stats['conflict'], svc_stats['unidentified'],
     rate(svc_stats['matched'], svc_stats['valid'])],
    ['商品评论', len(rev_events), rev_stats['excluded'], 0,
     rev_stats['valid'], rev_stats['matched'], 0, rev_stats['unidentified'],
     rate(rev_stats['matched'], rev_stats['valid'])],
    ['合计', len(web_events) + len(tt_events) + len(svc_events) + len(rev_events),
     total_excluded, total_dedup, total_events, total_matched, total_conflict, total_unid,
     rate(total_matched, total_events)],
]
w.style_sheet(ws2, hdr2, srows, [14, 11, 9, 10, 10, 10, 9, 9, 10],
    '棉朵BloomBaby · 客户行为整合报告 · 多源事件匹配与质量统计（窗口2025-09-01~10-31）',
    notes=['口径说明：①有效事件=原始-剔除-去重；②匹配率=已匹配÷有效事件；③冲突事件不计入已匹配也不计入未识别；④剔除含窗口外与测试数据（BD-008），去重按BD-006。'])
# Sheet3 未识别聚合
ws3 = wb.create_sheet('未识别事件聚合')
hdr3 = ['来源', '匿名标识', '事件数', '事件类型分布', '备注']
urows = []
for uid, cnt in unid_web.most_common():
    types = Counter(e['etype'] for e in web_rows if e['match'] == 'unidentified' and e['ukey'] == uid)
    urows.append(['独立站埋点', uid, cnt, '、'.join(f'{k}{v}' for k, v in types.most_common()), '未在ID映射表'])
for uid, cnt in unid_tt.most_common():
    types = Counter(e['etype'] for e in tt_rows if e['match'] == 'unidentified' and e['open_id'] == uid)
    urows.append(['TikTok Shop', uid, cnt, '、'.join(f'{k}{v}' for k, v in types.most_common()), '未在ID映射表'])
for em in unid_svc:
    cnt = sum(1 for e in svc_rows if e['match'] == 'unidentified' and e['contact'] == em)
    urows.append(['客服会话', em, cnt, '—', '联系方式未在映射表'])
urows.append(['商品评论', '（无有效订单号评论）', unid_rev, '—', 'BD-010无法归属'])
w.style_sheet(ws3, hdr3, urows, [12, 30, 8, 40, 24],
    '棉朵BloomBaby · 客户行为整合报告 · 未识别事件聚合（窗口2025-09-01~10-31）',
    notes=['口径说明：①未识别事件按匿名标识聚合，不归属任何客户；②独立站未识别74条来自10个匿名设备ID，TikTok未识别79条来自8个匿名用户；③商品评论未识别17条均为无有效订单号。'])
# Sheet4 口径与局限
ws4 = wb.create_sheet('口径与局限')
hdr4 = ['项目', '说明']
orows = [
    ['统计窗口', '2025-09-01~2025-10-31（含首尾，北京时间自然日），见附件06 BD-001'],
    ['匹配权威', '附件05 ID映射表为唯一权威；同一客户多标识事件归并到客户ID'],
    ['冲突处理', f"同一标识指向多客户的事件判冲突不归属：DEV-CF01(13条)、TT-CF01(5条)、TT-CF02(10条)、TT-CF03(12条)，合计40条"],
    ['去重口径', '同来源/同用户/同类型/同SKU/同自然日仅留1条；独立站去重3条、TikTok去重4条'],
    ['剔除口径', '窗口外与测试数据共4条（独立站3+TikTok 1）不计入统计'],
    ['未识别规模', f"未识别合计{total_unid}条：独立站74+TikTok79+客服4+评论17；其中访客型匿名标识为主体"],
    ['覆盖局限', '①Amazon渠道无行为埋点，仅订单数据，本报告不含其浏览行为；②会员ID覆盖率低（仅部分客户），大量事件经设备ID匹配，跨设备同人识别未覆盖；③评论多数无订单号归属，行为画像偏向交易与主动行为'],
    ['兴趣类目口径', f"TOP1按浏览+收藏+加购+商品点击+直播下单的SKU一级类目计数；仅{sum(1 for r in cust_rows if r['top_cat'] == '—')}名客户（CU-011/CU-012，设备ID冲突致网页事件全部判冲突）无商品兴趣事件记为\"—\""],
]
w.style_sheet(ws4, hdr4, orows, [14, 110],
    '棉朵BloomBaby · 客户行为整合报告 · 口径与局限说明',
    notes=['说明：本页为整合报告的口径声明与数据局限，供复核使用。'])
wb.save(os.path.join(DEL, '2025年10月客户行为数据整合报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
print(' del:', os.listdir(DEL))
