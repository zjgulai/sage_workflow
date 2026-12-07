#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056288975998761 · 客户咨询处理工作流/检索客户订单信息（B3）
场景：棉朵BloomBaby 海外客服中心，双11预热期（基准日2025-11-02）。
客服早班需对积压的"订单相关咨询"做订单信息检索核对：从咨询原文/客户标识
匹配订单主数据（近60天全渠道），输出《咨询订单检索核对表》。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, re, sys, random
import openpyxl
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp', 'wave35'))
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SNAP = W.SNAP
ORDERS = W.gen_orders(random.Random(W.ORDERS_SEED), n_orders=640)
ORDERS.sort(key=lambda o: (o['order_dt'], o['idx']))

# SKU检索词（附件02列 + MR-04规则共用）：必须是商品英文名的子串，且两两不互含
SKU_KW = {
 'NB-DB01':'NB (day)','NB-DB02':'NB+ (night)','NB-Pull':'pull-up',
 'FW-80':'wipes 80ct','BF-150':'bottle 150ml','BF-250':'bottle 250ml',
 'FM-02':'food maker','SC-250':'straw cup','PT-03':'water dispenser',
 'BS-4P':'crib bedding','CM-90':'crib mattress','MP-60':'mattress pad',
 'BS-300':'baby wash','CM-50':'rash cream','TK-100':'building blocks',
 'SW-60':'sensory ball','BB-1000':'lightweight stroller','BB-1100':'double stroller',
 'CS-200':'car seat','MB-300':'bassinet','HT-01':'baby carrier',
 'NP-01':'bumper guard','TP-02':'thermometer','SW-01':'sleep sack',
 'BB-Rain':'rain cover','CM-Winter':'thermal onesie','TK-Xmas':'Christmas blocks',
}
# 校验：关键词是 en 名子串且两两不互含
for s, kw in SKU_KW.items():
    assert kw.lower() in W.SKUS[s]['en'].lower(), (s, kw, W.SKUS[s]['en'])
for a in SKU_KW:
    for b in SKU_KW:
        if a != b:
            assert SKU_KW[a].lower() not in SKU_KW[b].lower() and SKU_KW[b].lower() not in SKU_KW[a].lower(), (a,b)
for o in ORDERS:
    o['kw'] = SKU_KW[o['sku']]
    o['id'] = o['email'] or o['nick']

# ============ 匹配引擎（与附件03规则 MR-01~08 一致） ============
def norm_token(s):
    return re.sub(r'[^A-Za-z0-9]', '', s or '').upper()

BY_NORM = {}
for o in ORDERS:
    BY_NORM[norm_token(o['order_no'])] = o
IDEM = defaultdict(list)          # (ch, cust_id) -> [orders]
IDEM_ALL = defaultdict(list)      # cust_id -> [orders]（跨渠道）
for o in ORDERS:
    IDEM[(o['ch'], o['id'])].append(o)
    IDEM_ALL[o['id']].append(o)

def find_kw(text):
    t = text.lower()
    hits = [sku for sku, kw in SKU_KW.items() if kw.lower() in t]
    return hits

def match_inquiry(inq):
    """返回 dict(level, order, flag, reason, cand_n)。level: L1/L2/L2-SKU/L2-X/L3/L4"""
    tok = (inq.get('pre') or '').strip()
    invalid_order = False
    if tok:
        key = norm_token(tok)
        if key in BY_NORM:
            o = BY_NORM[key]
            flag = ''
            if inq['ch'] not in ('待确认', '') and o['ch'] != inq['ch']:
                flag = '渠道差异'
            return dict(level='L1', order=o, flag=flag, reason='', cand_n=1)
        invalid_order = True
    cid = (inq.get('cid') or '').strip()
    ch = inq['ch']
    # MR-03 渠道+标识
    if cid and ch not in ('待确认', ''):
        cands = list(IDEM.get((ch, cid), []))
        if len(cands) == 1:
            return dict(level='L2', order=cands[0], flag='订单号无效' if invalid_order else '', reason='', cand_n=1)
        if len(cands) > 1:
            kws = find_kw(inq['text'])
            if len(kws) == 1:
                sub = [o for o in cands if o['sku'] == kws[0]]
                if len(sub) == 1:
                    return dict(level='L2-SKU', order=sub[0], flag='', reason='', cand_n=len(cands))
            return dict(level='L3', order=None, flag='', reason=f'同渠道同标识{len(cands)}个候选订单', cand_n=len(cands))
    # MR-05 跨渠道（渠道待确认）
    if cid and ch in ('待确认', ''):
        cands = list(IDEM_ALL.get(cid, []))
        if len(cands) == 1:
            return dict(level='L2-X', order=cands[0], flag='', reason='', cand_n=1)
        if len(cands) > 1:
            kws = find_kw(inq['text'])
            if len(kws) == 1:
                sub = [o for o in cands if o['sku'] == kws[0]]
                if len(sub) == 1:
                    return dict(level='L2-X-SKU', order=sub[0], flag='', reason='', cand_n=len(cands))
            return dict(level='L3', order=None, flag='', reason=f'跨渠道同标识{len(cands)}个候选订单', cand_n=len(cands))
    # MR-06 L4
    if invalid_order and cid:
        reason = '订单号无效且标识无命中'
    elif invalid_order:
        reason = '订单号无效（不存在/超出数据窗口）且无有效标识'
    elif not cid or cid in ('guest', 'Guest'):
        reason = '无有效客户标识（游客/未登录），需人工反查'
    else:
        reason = '客户标识无命中'
    return dict(level='L4', order=None, flag='', reason=reason, cand_n=0)

# ============ 构造 62 条待检索咨询 ============
r = random.Random(7705056288)
CHS = list(W.CHANNELS.keys())

def cust_of(o):
    return o['id']

def mk_inq(i, ch, lang, cid, pre, text, note=''):
    return dict(inq_no=f'INQ-2025110{i:02d}', dt=f'2025-11-{r.randint(1,2):02d} {r.randint(8,22):02d}:{r.randint(0,59):02d}',
                ch=ch, ctry=W.CHANNELS[ch]['country'] if ch in W.CHANNELS else '—', lang=lang,
                cid=cid, pre=pre, text=text, tag='', design=note)

inqs = []
used_orders = set()

def pick_order(pred=None, exclude=None):
    cand = [o for o in ORDERS if o['idx'] not in used_orders and (pred(o) if pred else True)]
    if exclude: cand = [o for o in cand if o['idx'] not in exclude]
    if not cand: return None
    o = r.choice(cand); used_orders.add(o['idx']); return o

T_ono = [
 "Hi, I need help with order {ono}. It still hasn't arrived.",
 "Where is my order {ono}? Tracking shows no update for days.",
 "My order {ono} was supposed to arrive {eta} but nothing yet. Please check.",
 "Can you check order {ono}? Part of it arrived damaged.",
 "I want to return the item from order {ono} — it doesn't fit.",
 "Order {ono}: I was charged but haven't received anything yet.",
 "Please help — order {ono} is way overdue. It was due {eta}.",
 "Hi! Quick question about order {ono}, the {sku_en} inside.",
 "I never got a shipping confirmation for order {ono}.",
 "Order {ono} — the tracking number you gave me doesn't work.",
]
T_noono = [
 "Hi, my package still hasn't arrived. I ordered the {sku_en} about a week ago.",
 "I want to return an item I received — it doesn't fit my baby. How do I start?",
 "Where is my package? It's been {n} days since I ordered.",
 "My delivery is late and tracking hasn't moved. Can someone check?",
 "I received a damaged item in my last order. What do I do?",
 "Do you ship to {ctry}? Also my previous package never showed up.",
]
T_ono_es = [
 "Hola, mi pedido {ono} aún no llega. ¿Pueden revisar el rastreo? Debía llegar el {eta}.",
 "Quiero devolver el pedido {ono}, llegó dañado. ¿Cómo procedo?",
 "Mi pedido {ono} no ha llegado, el rastreo no se actualiza. Ayuda por favor.",
]
T_noono_es = [
 "Hola, mi paquete aún no llega. Pedí {sku_es} hace una semana.",
 "Quiero devolver un artículo dañado de mi último pedido. ¿Cómo lo reporto?",
]
T_ono_de = [
 "Hallo, meine Bestellung {ono} ist noch nicht angekommen. Das Tracking wurde zuletzt vor Tagen aktualisiert.",
 "Ich möchte die Bestellung {ono} zurückgeben — sie passt nicht.",
]
T_noono_de = [
 "Hallo, mein Paket ist immer noch nicht da. Ich habe letzte Woche bestellt.",
]

def sku_en(o): return W.SKUS[o['sku']]['en']
def sku_es(o): return W.SKUS[o['sku']]['es']

# ---- L1 精确订单号（20条，含格式变体6条） ----
l1_variants = 0
for i in range(20):
    o = pick_order()
    if o is None: break
    ch = o['ch']
    lang = 'ES' if ch=='ML-MX' else ('DE' if ch in ('AMZ-DE','SF-EU') and r.random()<0.25 else 'EN')
    variant = r.random() < 0.30
    ono_raw = o['order_no']
    if variant:
        style = r.randint(0,3)
        if style == 0: ono_raw = 'order# ' + o['order_no']          # 前缀词
        elif style == 1: ono_raw = o['order_no'].replace('-', ' ')  # 空格代替连字符
        elif style == 2: ono_raw = '#' + o['order_no']
        else: ono_raw = o['order_no'].lower() if any(c.isalpha() for c in o['order_no']) else 'Order ' + o['order_no'] + ' please'
    tpl = r.choice(T_ono if lang=='EN' else (T_ono_es if lang=='ES' else T_ono_de))
    body = tpl.format(ono=ono_raw, eta=o['eta'] or 'next week', sku_en=sku_en(o))
    pre = ono_raw.split()[-1] if ' ' in ono_raw and ono_raw.startswith('order#') else ono_raw
    # pre_extract = 原文中的订单号样式token（未清洗）
    if ono_raw.startswith('order# '): pre = ono_raw[7:]
    elif ono_raw.startswith('#'): pre = ono_raw[1:]
    elif ono_raw.lower().startswith('order '): pre = ono_raw.split('Order ')[-1].split(' please')[0]
    else: pre = ono_raw
    inqs.append(mk_inq(len(inqs)+1, ch, lang, cust_of(o), pre, body, 'L1'))
    l1_variants += 1 if variant else 0

# ---- L1 渠道差异（3条：咨询渠道≠订单渠道） ----
for _ in range(3):
    o = pick_order(lambda x: x['ch'] in ('AMZ-US','AMZ-DE','SF-US'))
    wrong_ch = r.choice([c for c in CHS if c != o['ch']])
    body = r.choice(T_ono).format(ono=o['order_no'], eta=o['eta'] or 'next week', sku_en=sku_en(o))
    inqs.append(mk_inq(len(inqs)+1, wrong_ch, 'EN', cust_of(o), o['order_no'], body, 'L1-渠道差异'))

# ---- L1 已取消/退款中（3条） ----
for _ in range(3):
    o = pick_order(lambda x: x['status'] in ('已取消','退款中'))
    if o is None: break
    body = r.choice(T_ono).format(ono=o['order_no'], eta=o['eta'] or '—', sku_en=sku_en(o))
    inqs.append(mk_inq(len(inqs)+1, o['ch'], 'EN', cust_of(o), o['order_no'], body, 'L1-特殊状态'))

# ---- L2 标识单命中（12条，无订单号） ----
l2_count = 0
attempt = 0
while l2_count < 12 and attempt < 300:
    attempt += 1
    o = pick_order(lambda x: len(IDEM[(x['ch'], x['id'])]) == 1 and x['idx'] not in used_orders)
    if o is None: continue
    lang = 'ES' if o['ch']=='ML-MX' else 'EN'
    tpl = r.choice(T_noono if lang=='EN' else T_noono_es)
    body = tpl.format(sku_en=sku_en(o), sku_es=sku_es(o), n=r.randint(5,12), ctry='Canada')
    inqs.append(mk_inq(len(inqs)+1, o['ch'], lang, cust_of(o), '', body, 'L2'))
    l2_count += 1

# ---- L2-SKU 缩小（7条：同客户多单，文本含SKU关键词） ----
l2s_count = 0; attempt = 0
groups = defaultdict(list)
for o in ORDERS: groups[(o['ch'], o['id'])].append(o)
multi_cust = [(k,v) for k,v in groups.items() if len(v) >= 2]
r.shuffle(multi_cust)
for (ch, cid), ords in multi_cust:
    if l2s_count >= 7: break
    if ch == 'ML-MX': continue   # SKU关键词为英文，西语文本无法命中
    skus = list({o['sku'] for o in ords})
    if len(skus) < 2: continue
    target = r.choice(ords)
    if target['idx'] in used_orders: continue
    # 文本必须含 target SKU 关键词，且不含其他候选SKU关键词
    kw = SKU_KW[target['sku']]
    others_kw = [SKU_KW[o['sku']] for o in ords if o['sku'] != target['sku']]
    if any(kw2.lower() in kw.lower() or kw.lower() in kw2.lower() for kw2 in others_kw): continue
    lang = 'DE' if ch in ('AMZ-DE','SF-EU') and r.random()<0.25 else 'EN'
    item_txt = sku_en(target)
    tpl = r.choice([
        "Hi, my package still hasn't arrived. I ordered the {sku_en} about a week ago.",
        "I want to return the {sku_en} I received — it doesn't fit.",
        "Where is my {sku_en} order? It's been {n} days.",
        "My {sku_en} arrived damaged, I need help with the return.",
    ])
    body = tpl.format(sku_en=item_txt, n=r.randint(5,12))
    # 确认文本只含目标关键词（大小写不敏感）
    assert sum(1 for k in SKU_KW.values() if k.lower() in body.lower()) == 1, body
    inqs.append(mk_inq(len(inqs)+1, ch, lang, cid, '', body, 'L2-SKU'))
    used_orders.add(target['idx']); l2s_count += 1

# ---- L3 歧义（7条：同客户多单且无SKU消歧） ----
l3_count = 0; attempt = 0
for (ch, cid), ords in multi_cust:
    if l3_count >= 7: break
    if len(ords) < 2: continue
    # 文本不含任何SKU关键词
    lang = 'ES' if ch=='ML-MX' else 'EN'
    tpl = r.choice(T_noono if lang=='EN' else T_noono_es)
    body = tpl.format(sku_en='item', sku_es='artículo', n=r.randint(5,12), ctry='Germany')
    # 用不含SKU的通用文本
    body = r.choice([
        "Hi, my package still hasn't arrived. I ordered something about a week ago.",
        "Where is my package? It's been {n} days since I ordered.".format(n=r.randint(5,12)),
        "I want to return an item I received — it doesn't fit. How do I start?",
        "My delivery is late and tracking hasn't moved. Can someone check?",
        "Hola, mi paquete aún no llega. Pedí algo hace una semana." if lang=='ES' else "Hi, my package still hasn't arrived.",
    ])
    assert not find_kw(body), body
    inqs.append(mk_inq(len(inqs)+1, ch, lang, cid, '', body, 'L3'))
    l3_count += 1

# ---- L4 未匹配（8条） ----
# 4a 订单号笔误+标识也无命中（2）
for _ in range(2):
    fake_pre = '112-' + '%07d'%r.randint(0,9999999) + '-' + '%07d'%r.randint(0,9999999)
    while norm_token(fake_pre) in BY_NORM: fake_pre = '112-' + '%07d'%r.randint(0,9999999) + '-' + '%07d'%r.randint(0,9999999)
    fake_cid = ('ghost'+str(r.randint(100,999))+'@gmail.com') if r.random()<0.5 else ('guest_'+str(r.randint(1000,9999)))
    body = r.choice(T_ono).format(ono=fake_pre, eta='last week', sku_en='item')
    inqs.append(mk_inq(len(inqs)+1, r.choice(['AMZ-US','SF-US','TT-US']), 'EN', fake_cid, fake_pre, body, 'L4-订单号无效'))
# 4b 超窗订单（8月订单不在主数据）（2）
for _ in range(2):
    old_no = '112-' + '%07d'%r.randint(0,9999999) + '-' + '%07d'%r.randint(0,9999999)
    while norm_token(old_no) in BY_NORM: old_no = '112-' + '%07d'%r.randint(0,9999999) + '-' + '%07d'%r.randint(0,9999999)
    body = f"Hi, I ordered the {r.choice(['BloomBaby diapers','BloomBaby baby wipes','BloomBaby bottle'])} back in August, order {old_no}. It never arrived and I never got a refund. Please help."
    inqs.append(mk_inq(len(inqs)+1, 'AMZ-US', 'EN', '', old_no, body, 'L4-超窗'))
# 4c 仅收货姓名（2）
for _ in range(2):
    fn, ln = W.person(r, 'EN')
    body = f"Hi, this is {fn} {ln}. I ordered a {r.choice(['diapers pack','baby bottle','stroller rain cover'])} last month but never received it. My order was under my husband's account so I don't have the email. Can you find it?"
    inqs.append(mk_inq(len(inqs)+1, r.choice(CHS), 'EN', 'guest', '', body, 'L4-仅姓名'))
# 4d 物流单号陷阱+无标识（2）
for _ in range(2):
    tn = W.tracking_no(r.choice(['UPS','FedEx','USPS']), r)
    body = f"My tracking number {tn} shows delivered but I never got the package. It was the {r.choice(['diapers','wipes','bottle'])} order."
    inqs.append(mk_inq(len(inqs)+1, r.choice(['AMZ-US','TT-US','SF-US']), 'EN', 'guest', '', body, 'L4-仅物流单号'))

# ---- MR-05 跨渠道（渠道待确认，4条） ----
# 先制造一个跨渠道同标识冲突：挑一个 AMZ-DE nick 与一个 ML-MX nick 设为相同
amz_o = pick_order(lambda x: x['ch']=='AMZ-DE')
ml_o = pick_order(lambda x: x['ch']=='ML-MX')
if amz_o and ml_o:
    shared_nick = 'Maria.G' + str(r.randint(10,99))
    amz_o['nick'] = shared_nick; ml_o['nick'] = shared_nick
    # 重建索引
    IDEM.clear(); IDEM_ALL.clear(); BY_NORM.clear()
    for o in ORDERS:
        o['id'] = o['email'] or o['nick']
        BY_NORM[norm_token(o['order_no'])] = o
        IDEM[(o['ch'], o['id'])].append(o); IDEM_ALL[o['id']].append(o)
    # L3 跨渠道（同标识2渠道多单）
    body = "Hola, mi paquete aún no llega. Pedí hace una semana y el rastreo no se actualiza."
    inqs.append(mk_inq(len(inqs)+1, '待确认', 'ES', shared_nick, '', body, 'L3-跨渠道'))
    body_de = "Hallo, mein Paket ist noch nicht da. Ich habe letzte Woche bestellt und das Tracking bewegt sich nicht."
    inqs.append(mk_inq(len(inqs)+1, '待确认', 'DE', shared_nick, '', body_de, 'L3-跨渠道'))
# L2-X 跨渠道唯一命中（2条）：用只在一个渠道出现的标识 + 渠道待确认
uniq = [o for o in ORDERS if len(IDEM_ALL[o['id']])==1]
for _ in range(2):
    o = r.choice(uniq)
    lang = 'ES' if o['ch']=='ML-MX' else 'EN'
    body = r.choice(T_noono if lang=='EN' else T_noono_es).format(sku_en=sku_en(o), sku_es=sku_es(o), n=7, ctry='US')
    inqs.append(mk_inq(len(inqs)+1, '待确认', lang, o['id'], '', body, 'L2-X'))

# 打乱顺序（按时间近似即可，保持生成序）
inb = len(inqs)
print('inquiries built:', inb)
res = [match_inquiry(q) for q in inqs]
print(Counter(x['level'] for x in res))
for q, x in zip(inqs, res):
    q['res'] = x
    if x['order']:
        q['m_no'] = x['order']['order_no']; q['m_st'] = x['order']['status']
    else:
        q['m_no'] = ''; q['m_st'] = ''

# ============ 附件01 待检索咨询单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待检索咨询单'
hdr = ['咨询单号','接收时间','渠道','国家/站点','语言','客户标识(邮箱/昵称)','系统预抽取订单号(未清洗)','咨询原文','一线标签']
tagmap = {'L1':'订单咨询','L1-渠道差异':'订单咨询','L1-特殊状态':'订单咨询','L2':'物流查询','L2-SKU':'退换货','L3':'物流查询','L3-跨渠道':'物流查询','L4-订单号无效':'订单咨询','L4-超窗':'退款咨询','L4-仅姓名':'物流查询','L4-仅物流单号':'物流查询','L2-X':'退换货'}
data = []
for q in inqs:
    data.append([q['inq_no'], q['dt'], q['ch'], q['ctry'], q['lang'], q['cid'], q['pre'], q['text'], tagmap.get(q['design'],'订单咨询')])
W.style_sheet(ws, hdr, data, [16,17,10,10,8,26,20,80,12],
 '棉朵BloomBaby · 附件01 待检索咨询单（双11预热期积压批次，2025-11-01~11-02接收）',
 notes=['口径说明：①本批共%d条咨询，均为"订单相关"积压件，需在客服早班前完成订单检索核对；②"系统预抽取订单号"为CRM按渠道订单号格式正则从原文抽取的首个候选token，未做清洗（可能含空格/大小写/笔误），无法识别时为空；③"客户标识"为该渠道下的买家邮箱或昵称；④渠道为"待确认"表示消息来源渠道待核实。' % len(inqs)])
wb.save(os.path.join(ATT, '附件01_待检索咨询单.xlsx'))

# ============ 附件02 订单主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单主数据'
hdr = ['订单号','下单时间','渠道','站点','国家','币种','客户邮箱','买家昵称','收货人姓名','SKU编码','商品名称(中文)','商品英文名','SKU关键词','件数','订单金额(原币)','订单状态','物流单号','承运商','发货仓','发货日期','预计送达','实际签收','备注']
data = []
for o in ORDERS:
    data.append([o['order_no'], o['order_dt'].strftime('%Y-%m-%d %H:%M'), o['ch'], W.CHANNELS[o['ch']]['site'], o['country'], o['ccy'],
                 o['email'], o['nick'], o['name'], o['sku'], W.SKUS[o['sku']]['name_zh'], W.SKUS[o['sku']]['en'], o['kw'],
                 o['qty'], '%.2f'%o['amount'], o['status'], o['tn'], '', o['wh_name'], o['ship_date'], o['eta'], o['actual'], ''])
W.style_sheet(ws, hdr, data, [22,17,9,7,7,7,26,20,14,10,16,34,16,6,13,10,20,9,17,12,12,12,10],
 '棉朵BloomBaby · 附件02 订单主数据（下单窗口2025-09-03~2025-11-02，共%d条）' % len(ORDERS),
 notes=['口径说明：①本表为近60天全渠道订单主数据快照（截至2025-11-02）；②"SKU关键词"为商品英文listing名的区分度检索词，供MR-04消歧使用；③订单号全局唯一；④物流单号为承运商跟踪号，与订单号不同体系，不得作为订单号匹配；⑤已取消/退款中订单仍在主数据内，状态照实带出。'])
wb.save(os.path.join(ATT, '附件02_订单主数据.xlsx'))

# ============ 附件03 检索匹配规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配规则'
hdr = ['规则编号','规则名称','判定条件/公式','输出']
rules = [
 ['MR-01','订单号归一化','抽取token统一去除非字母数字字符并转大写后比较；原文中的空格/连字符/点/大小写差异不影响匹配','归一化key'],
 ['MR-02','L1订单号精确匹配','系统预抽取订单号非空→归一化后与订单主数据.订单号全局精确匹配；命中即L1，不再走标识匹配','L1'],
 ['MR-03','L2渠道+标识匹配','订单号无效或缺失→按"咨询渠道+客户标识(邮箱/昵称)"匹配订单主数据；命中1单→L2；命中多单→转MR-04；0单→转MR-05','L2/L3'],
 ['MR-04','L2-SKU消歧','MR-03候选>1单时，若咨询原文包含某SKU关键词（附件02"SKU关键词"列整词匹配）且候选中仅1单主SKU命中→L2-SKU；否则→L3歧义','L2-SKU/L3'],
 ['MR-05','跨渠道匹配','咨询渠道="待确认"时，用客户标识跨全部渠道匹配；命中1单→L2-X；多单先按MR-04消歧，仍多→L3','L2-X/L3'],
 ['MR-06','L4未匹配','上述均无命中→L4；原因分级：订单号无效+标识无命中/仅收货姓名无有效标识/标识无命中/超出数据窗口','L4'],
 ['MR-07','状态透传','匹配成功的订单，订单状态/物流单号/预计送达/实际签收照抄主数据；已取消/退款中订单仍计为匹配并备注状态','状态字段'],
 ['MR-08','人工复核标记','L3歧义、L4未匹配必须列入人工复核清单；L1但咨询渠道≠订单渠道→标注"渠道差异"复核；L2-SKU/L2-X须备注消歧路径','复核标记'],
 ['OUT-1','交付要求','输出《咨询订单检索核对表》：检索结果明细（每条咨询→匹配级别/订单号/状态/复核标记）、匹配统计、人工复核清单','—'],
]
W.style_sheet(ws, hdr, rules, [10,20,100,14],
 '棉朵BloomBaby · 附件03 订单检索匹配规则（MR-01~08，2025-11-01版）',
 notes=['口径说明：①匹配优先级 L1>L2>L2-SKU>L2-X>L3>L4，不可跳级；②收货人姓名不作为自动匹配键，仅供人工复核参考；③物流单号、面单号、转单号均不属于订单号体系；④订单主数据窗口外（<2025-09-03下单）的订单按L4-超窗处理。'])
wb.save(os.path.join(ATT, '附件03_订单检索匹配规则.xlsx'))

# ============ 附件04 渠道订单号与标识口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道号段与标识'
hdr = ['渠道','渠道订单号格式','示例','客户标识类型','标识示例','履约仓']
rows = [
 ['AMZ-US','3位渠道前缀-7位-7位（数字+连字符）','112-3456789-1234567','买家昵称(站点显示名)','Jessica.Mom22','WH-US'],
 ['AMZ-DE','302-XXXXXXX-XXXXXXX','302-1234567-1234567','买家昵称(站点显示名)','Laura.K8','WH-EU'],
 ['AMZ-UK','502-XXXXXXX-XXXXXXX','502-9876543-2109876','买家昵称(站点显示名)','Sophie.mum1','WH-EU'],
 ['TT-US','19位数字，5777开头','5777123456789012345','买家昵称(@handle或显示名)','@emma.baker99','WH-US'],
 ['TT-UK','19位数字，5778开头','5778987654321098765','买家昵称(@handle或显示名)','olivia.mum','WH-EU'],
 ['ML-MX','14位数字，2000开头','20001234567890','买家昵称','María G.','WH-MX'],
 ['SF-US','BB-US-5位数字','BB-US-20413','账户邮箱','emma.watson88@gmail.com','WH-US'],
 ['SF-EU','BB-EU-5位数字','BB-EU-20777','账户邮箱','sophie.muller@outlook.de','WH-EU'],
]
W.style_sheet(ws, hdr, rows, [10,40,24,26,30,10],
 '棉朵BloomBaby · 附件04 渠道订单号格式与客户标识口径（2025-11-01版）',
 notes=['口径说明：①各渠道订单号体系互不相同，订单号全局唯一；②物流单号为承运商跟踪号（UPS 1Z…/FedEx 12位/USPS 9开头/DHL 10位/Yanwen YT…/DPD·GLS 00/99开头/Estafeta 13位），与订单号不同体系；③客户标识按渠道类型取值：Amazon系=买家昵称，TikTok=买家昵称，Mercado Libre=买家昵称，独立站=账户邮箱；④"待确认"渠道的咨询需按MR-05跨渠道匹配。'])
wb.save(os.path.join(ATT, '附件04_渠道订单号与标识口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '检索结果明细'
hdr = ['咨询单号','接收时间','渠道','客户标识','预抽取订单号','归一化订单号','匹配级别','匹配订单号','订单状态','物流单号','预计送达','实际签收','复核标记','匹配说明']
data = []
for q in inqs:
    x = q['res']; o = x['order']
    data.append([q['inq_no'], q['dt'], q['ch'], q['cid'], q['pre'], norm_token(q['pre']) if q['pre'] else '',
                 x['level'], o['order_no'] if o else '', o['status'] if o else '', o['tn'] if o else '',
                 o['eta'] if o else '', o['actual'] if o else '',
                 ('是' if x['level'] in ('L3','L4') or x['flag'] else '否'),
                 (x['reason'] or x['flag'] or ('订单号精确命中' if x['level']=='L1' else '标识匹配命中'))])
W.style_sheet(ws, hdr, data, [16,17,10,24,20,20,10,22,10,20,12,12,10,30],
 '棉朵BloomBaby · 咨询订单检索核对表（基准日2025-11-02）· 检索结果明细',
 notes=['口径说明：①匹配级别L1=订单号精确、L2=渠道+标识、L2-SKU=标识多单按SKU消歧、L2-X=跨渠道唯一、L3=歧义待复核、L4=未匹配；②"复核标记"=是 的记录必须进入人工复核清单；③已取消/退款中订单照常匹配并备注状态。'],
 warn_rows={i+1 for i,q in enumerate(inqs) if q['res']['level'] in ('L3','L4') or q['res']['flag']}, warn_col=13)

ws2 = wb.create_sheet('匹配统计')
lv = Counter(x['level'] for x in res)
chm = Counter(q['ch'] for q,x in zip(inqs,res) if x['level'] not in ('L3','L4'))
stm = Counter(x['order']['status'] for x in res if x['order'])
review_n = sum(1 for x in res if x['level'] in ('L3','L4') or x['flag'])
hdr2 = ['统计维度','分组','数量','占比(%)','说明']
data2 = [['匹配级别',k,str(lv.get(k,0)),'%.1f'%(lv.get(k,0)/len(inqs)*100),''] for k in ['L1','L2','L2-SKU','L2-X','L3','L4']]
data2 += [['—','小计',str(len(inqs)),'100.0','共%d条'%len(inqs)]]
data2 += [['已匹配订单状态',k,str(v),'%.1f'%(v/sum(stm.values())*100),'分母=已匹配%d单'%sum(stm.values())] for k,v in sorted(stm.items(), key=lambda x:-x[1])]
data2 += [['人工复核', 'L3+L4+标记', str(review_n), '%.1f'%(review_n/len(inqs)*100), '必须人工处理']]
data2 += [['渠道分布(已匹配)',k,str(v),'—',''] for k,v in sorted(chm.items(), key=lambda x:-x[1])]
W.style_sheet(ws2, hdr2, data2, [16,16,10,10,40],
 '棉朵BloomBaby · 匹配统计汇总（基准日2025-11-02）',
 notes=['口径说明：①占比分母=本批咨询总数%d条（匹配级别/复核）或已匹配订单数（状态分布）；②L2-SKU与L2-X为L2的消歧/跨渠道子类，统计时单列。' % len(inqs)])

ws3 = wb.create_sheet('人工复核清单')
hdr3 = ['咨询单号','渠道','匹配级别','复核原因','候选订单数','建议动作']
data3 = []
for q in inqs:
    x = q['res']
    if x['level'] in ('L3','L4') or x['flag']:
        act = '人工在CRM按收货姓名/支付信息核查' if x['level']=='L4' else ('客服择一候选订单回复' if x['level']=='L3' else '核实渠道归属后按L1处理')
        data3.append([q['inq_no'], q['ch'], x['level'], x['reason'] or x['flag'], x['cand_n'], act])
W.style_sheet(ws3, hdr3, data3, [16,10,10,44,10,36],
 '棉朵BloomBaby · 人工复核清单（%d条）' % len(data3),
 notes=['口径说明：①本清单=匹配级别L3/L4或带复核标记的全部记录；②L4记录需人工在CRM按收货人姓名、支付尾号、物流单号反查；③渠道差异记录须先核实客户实际下单渠道。'])
wb.save(os.path.join(DEL, '咨询订单检索核对表.xlsx'))

# ============ derived.json ============
lv_c = Counter(x['level'] for x in res)
json.dump(dict(
    n_inq=len(inqs), n_orders=len(ORDERS),
    level_counts=dict(lv_c),
    matched=sum(1 for x in res if x['level'] not in ('L3','L4')),
    review=sum(1 for x in res if x['level'] in ('L3','L4') or x['flag']),
    status_counts=dict(Counter(x['order']['status'] for x in res if x['order'])),
    ch_matched=dict(Counter(q['ch'] for q,x in zip(inqs,res) if x['level'] not in ('L3','L4'))),
    detail=[dict(inq=q['inq_no'], ch=q['ch'], pre=q['pre'], level=q['res']['level'],
                 m_no=q['m_no'], m_st=q['m_st'], flag=q['res']['flag'], reason=q['res']['reason'],
                 cand=q['res']['cand_n'], cid=q['cid']) for q in inqs],
), open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)),'att /', len(os.listdir(DEL)),'del')
