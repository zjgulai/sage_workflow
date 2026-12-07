#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055573930905386 · 交易反欺诈工作流/提取交易风险特征
场景：朵芽母婴跨境平台 Dooya 风控组，2025-10-25~10-31 双11前交易风险
特征提取与评分分级。规则RF-01~10+RF-11强制人工，阈值/权重全部写入附件03，
黑名单写入附件04，买家画像写入附件02，交易流水写入附件01。
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import datetime, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
import wave33_common as W
from wave33_common import style_sheet, save_wb, usd, r2
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

rng = random.Random(20251101)
PLATFORM = '朵芽母婴跨境平台 Dooya'
D0, D1 = datetime(2025,10,25), datetime(2025,10,31,23,59)

# ============ 商家池（沿用平台商家池子集） ============
MCH = [('M-1001','婴芽日用旗舰店'),('M-1002','棉朵官方旗舰'),('M-1004','宝贝出行馆'),
       ('M-1005','萌萌玩具屋'),('M-1006','小象服饰店'),('M-1007','朵芽自营仓'),
       ('M-1008','乐孕母婴馆'),('M-1010','安途车品专营'),('M-1011','蜜芽喂养馆'),
       ('M-1013','云朵家居旗舰'),('M-1014','乐乐母婴甄选'),('M-1015','朵芽海外专营')]
CAT_OF = {'M-1001':'快消','M-1002':'快消','M-1004':'大件','M-1005':'玩具','M-1006':'服饰',
          'M-1007':'快消','M-1008':'快消','M-1010':'大件','M-1011':'快消','M-1013':'家居',
          'M-1014':'快消','M-1015':'快消'}
CAT_MEDIAN = {'快消':180,'大件':700,'家居':260,'服饰':120,'玩具':110}   # F1阈值=3×中位数
CAT_BAND  = {'快消':(60,420),'大件':(300,1400),'家居':(100,600),'服饰':(40,260),'玩具':(35,220)}

# ============ 黑名单/可疑名单（附件04） ============
IP_BLACK = ['203.0.113.44','203.0.113.87','198.51.100.23','192.0.2.156','203.0.113.201','198.51.100.77','192.0.2.240','203.0.113.9']
DEV_BLACK = ['DEV-88F2A1','DEV-77B3C9','DEV-66D1E4','DEV-55A7F2','DEV-44C8B6','DEV-33E9D1']
BIN_RISK_PREFIX = ['356600','537872','404942','518798','379240']
HIGH_RISK_CTRY = ['VN','NG','CO','UA','GH','RO','PH','KE']   # ISO-2: 越南/尼日利亚/哥伦比亚/乌克兰/加纳/罗马尼亚/菲律宾/肯尼亚
CTRY_NAME = {'US':'美国','CA':'加拿大','GB':'英国','DE':'德国','FR':'法国','AU':'澳大利亚','MX':'墨西哥',
             'VN':'越南','NG':'尼日利亚','CO':'哥伦比亚','UA':'乌克兰','GH':'加纳','RO':'罗马尼亚','PH':'菲律宾','KE':'肯尼亚'}

# ============ 规则定义（附件03） ============
FEATURES = [  # (code, name, formula, weight)
 ('F1','金额偏离','订单金额>3×类目中位数(快消540/大件2100/家居780/服饰360/玩具330)',20),
 ('F2','高频下单','买家近24h下单数≥5',25),
 ('F3','新客大额','注册<7天且金额>$300',15),
 ('F4','收货地不一致','收货国≠账单国',10),
 ('F5','名单命中','IP/设备/卡BIN任一命中黑名单',30),
 ('F6','预付卡支付','支付方式=预付卡',10),
 ('F7','历史拒付/高退款','历史拒付≥1笔或近90天退款率>20%',20),
 ('F8','高风险收货国','收货国∈高风险名单且金额>$150',15),
 ('F9','深夜批量下单','UTC 0-6点且近24h深夜单≥3',10),
 ('F10','同IP多买家','同IP近24h关联买家≥5',20),
]
W_ = {f[0]: f[3] for f in FEATURES}
SCORE_CAP = 100
LV_BLOCK, LV_REVIEW, LV_PASS = 70, 40, 0   # ≥70拦截 / 40-69人工 / <40放行

def cat_threshold(cat): return CAT_MEDIAN[cat]*3

# ============ 买家画像生成 ============
# buyer dict: buyer_id, register_days, lifetime_orders, orders_90d, orders_24h,
#             night_orders_24h, prior_chargebacks, refunds_90d, refund_rate_pct
BUYERS = {}
def new_buyer(bid, **kw):
    b = dict(buyer_id=bid, register_days=rng.randint(30,1500), lifetime_orders=rng.randint(5,120),
             orders_90d=rng.randint(2,20), orders_24h=rng.randint(0,4), night_orders_24h=rng.randint(0,2),
             prior_chargebacks=0, refunds_90d=rng.randint(0,3), refund_rate_pct=round(rng.uniform(1,15),1))
    b.update(kw); BUYERS[bid] = b; return b

# ============ 交易流水生成 ============
# txn dict: txn_id, order_no, merchant, category, item_qty, amount_usd, pay_method, card_bin,
#           device_id, ip_address, ip_country, shipping_country, billing_country, order_ts,
#           hour_utc, ip_distinct_buyers_24h, buyer_id
TXNS = []
seq = 0
PAY_NORMAL = ['信用卡']*55 + ['借记卡']*25 + ['PayPal']*12 + ['ApplePay']*8
SAFE_CTRY = ['US','CA','GB','DE','FR','AU','MX']
BIN_NORMAL = ['424242','545454','371449','601100','353011','411111']

def rand_ts():
    return D0 + timedelta(seconds=rng.randint(0, int((D1-D0).total_seconds())))

def add_txn(**kw):
    global seq
    seq += 1
    t = dict(txn_id=f'TXN-2025-{seq:05d}', order_no=f'DY-2025-{rng.randint(800000,899999)}',
             merchant=rng.choice(MCH)[0], item_qty=rng.randint(1,3),
             pay_method=rng.choice(PAY_NORMAL), card_bin=rng.choice(BIN_NORMAL),
             device_id=f'DEV-{rng.randint(1000,9999):04d}',
             ip_address=f'{rng.randint(11,223)}.{rng.randint(0,255)}.{rng.randint(0,255)}.{rng.randint(1,254)}',
             ip_country='US', shipping_country='US', billing_country='US',
             order_ts=rand_ts(), hour_utc=0, ip_distinct_buyers_24h=rng.randint(1,3),
             buyer_id='', amount_usd=0.0)
    t.update(kw); t['merchant_name'] = dict(MCH)[t['merchant']]; t['category'] = CAT_OF[t['merchant']]
    t['order_ts'] = t['order_ts'] if isinstance(t['order_ts'], datetime) else datetime.strptime(t['order_ts'],'%Y-%m-%d %H:%M')
    t['hour_utc'] = t['order_ts'].hour; t['amount_usd'] = round(t['amount_usd'],2)
    TXNS.append(t); return t

# ---- 正常交易 ~150 笔（少量单特征放行案例） ----
for i in range(150):
    mch = rng.choice(MCH); cat = CAT_OF[mch[0]]
    lo, hi = CAT_BAND[cat]
    amt = round(rng.uniform(lo, min(hi, cat_threshold(cat)*0.85)), 2)
    ship = rng.choices(SAFE_CTRY, weights=[55,10,12,8,5,5,5])[0]
    bill = ship if rng.random() < 0.94 else rng.choice([c for c in SAFE_CTRY if c != ship])
    bid = f'B-N{rng.randint(1,110):03d}'
    if bid not in BUYERS:
        new_buyer(bid)
    ipd = rng.choices([1,2,3,4,5,6], weights=[30,30,20,10,7,3])[0]
    ts = rand_ts()
    add_txn(buyer_id=bid, merchant=mch[0], amount_usd=amt, ip_country=ship,
            shipping_country=ship, billing_country=bill,
            ip_distinct_buyers_24h=ipd, order_ts=ts,
            device_id=rng.choice([f'DEV-{rng.randint(1000,9999):04d}' for _ in range(3)]))

# ---- 构造案例（每案例独立买家，属性精确命中规则边界/组合） ----
CRAFT = []
def craft(tag, **kw):
    prof = kw.pop('buyer', None) or {}
    t = add_txn(**kw); t['craft_tag'] = tag; t['buyer_profile'] = prof
    bid = f'B-C{len(CRAFT)+1:03d}'; t['buyer_id'] = bid
    if prof:   # 显式画像（键名与附件02一致）
        BUYERS[bid] = dict(buyer_id=bid, register_days=prof.get('register_days',30),
                           lifetime_orders=prof.get('lifetime_orders',10),
                           orders_90d=prof.get('orders_90d',5),
                           orders_24h=prof.get('orders_24h',1),
                           night_orders_24h=prof.get('night_orders_24h',0),
                           prior_chargebacks=prof.get('prior_chargebacks',0),
                           refunds_90d=prof.get('refunds_90d',0),
                           refund_rate_pct=prof.get('refund_rate_pct',5.0))
    else:      # 扁平参数风格
        BUYERS[bid] = dict(buyer_id=bid, register_days=kw.get('reg_days',30), lifetime_orders=kw.get('life',10),
                           orders_90d=kw.get('o90',5), orders_24h=kw.get('o24',1), night_orders_24h=kw.get('no24',0),
                           prior_chargebacks=kw.get('cb',0), refunds_90d=kw.get('ref',0),
                           refund_rate_pct=kw.get('rr',5.0))
    CRAFT.append(tag); return t

BLACK_IP = IP_BLACK[0]; BLACK_DEV = DEV_BLACK[0]; RISK_BIN = BIN_RISK_PREFIX[0]+'123'
VN, NG = 'VN', 'NG'
# C01 F5单独(黑名单IP)→score30→RF-11人工
craft('C01_F5_IP黑名单', buyer=dict(register_days=300), amount_usd=120, merchant='M-1008', category=None,
      ip_address=BLACK_IP, pay_method='信用卡', shipping_country='US', billing_country='US')
# C02 F5+F1+F7=70 拦截边界
craft('C02_拦截70分边界', buyer=dict(register_days=200, prior_chargebacks=1, refund_rate_pct=25.0),
      amount_usd=800, merchant='M-1013', pay_method='信用卡', shipping_country='US', billing_country='US',
      ip_address=IP_BLACK[3])
# C03 F5+F2+F7=75 拦截
craft('C03_拦截75分', buyer=dict(register_days=400, orders_24h=6, prior_chargebacks=2, refund_rate_pct=30.0),
      amount_usd=250, merchant='M-1002', pay_method='借记卡', shipping_country='CA', billing_country='CA',
      device_id=BLACK_DEV)
# C04 F5+F8+F9+F10+F3=90 拦截
craft('C04_拦截90分', reg_days=3, life=1, o24=2, no24=4, amount_usd=900, merchant='M-1010',
      pay_method='预付卡', shipping_country='VN', billing_country='US', device_id=BLACK_DEV,
      card_bin=RISK_BIN, ip_distinct_buyers_24h=7, order_ts=datetime(2025,10,28,2,30))
# C05 F2+F7+F1+F8=80 拦截(无黑名单)
craft('C05_拦截80分', buyer=dict(register_days=500, orders_24h=8, prior_chargebacks=1, refund_rate_pct=22.0),
      amount_usd=800, merchant='M-1013', pay_method='信用卡', shipping_country='NG', billing_country='NG',
      ip_distinct_buyers_24h=2)
# C06 F1+F2+F8=60 人工
craft('C06_人工60分', buyer=dict(register_days=100, orders_24h=5),
      amount_usd=650, merchant='M-1005', pay_method='PayPal', shipping_country='VN', billing_country='VN')
# C07 F7+F4+F8+F6=55 人工
craft('C07_人工55分', buyer=dict(register_days=150, prior_chargebacks=1, refund_rate_pct=28.0),
      amount_usd=200, merchant='M-1006', pay_method='预付卡', shipping_country='CO', billing_country='US')
# C08 F10+F2+F9=55 人工
craft('C08_人工55分', buyer=dict(register_days=90, orders_24h=6, night_orders_24h=4),
      amount_usd=160, merchant='M-1011', pay_method='信用卡', shipping_country='US', billing_country='US',
      ip_distinct_buyers_24h=6, order_ts=datetime(2025,10,27,4,15))
# C09 F3+F1+F6=45 人工
craft('C09_人工45分', reg_days=2, life=0, o24=1, amount_usd=400, merchant='M-1006', pay_method='预付卡',
      shipping_country='US', billing_country='US')
# C10 F4+F6+F8+F9=45 人工
craft('C10_人工45分', buyer=dict(register_days=60, orders_24h=1, night_orders_24h=3),
      amount_usd=170, merchant='M-1015', pay_method='预付卡', shipping_country='NG', billing_country='US',
      order_ts=datetime(2025,10,30,1,20))
# C11 F1+F4+F6=40 人工(恰好40分边界)
craft('C11_人工40分边界', buyer=dict(register_days=45), amount_usd=380, merchant='M-1006',
      pay_method='预付卡', shipping_country='DE', billing_country='FR')
# C12 F7单独 → RF-11人工(20分)
craft('C12_人工20分F7', buyer=dict(register_days=365, prior_chargebacks=1, refund_rate_pct=5.0),
      amount_usd=95, merchant='M-1001', pay_method='信用卡', shipping_country='US', billing_country='US')
# C13 F5+F6=40 人工(黑名单+恰好40分)
craft('C13_人工40分黑名单', buyer=dict(register_days=80), amount_usd=88, merchant='M-1005',
      pay_method='预付卡', ip_address=IP_BLACK[1], shipping_country='US', billing_country='US')
# C14 F2+F10=45 人工
craft('C14_人工45分', buyer=dict(register_days=200, orders_24h=5),
      amount_usd=110, merchant='M-1008', pay_method='信用卡', shipping_country='GB', billing_country='GB',
      ip_distinct_buyers_24h=5)
# C15 F1+F9=30 放行(大额深夜但无强制规则)
craft('C15_放行30分', buyer=dict(register_days=120, orders_24h=1, night_orders_24h=3),
      amount_usd=800, merchant='M-1013', pay_method='PayPal', shipping_country='US', billing_country='US',
      order_ts=datetime(2025,10,26,3,40))
# C16~C22 单特征放行
craft('C16_放行15分F8', buyer=dict(register_days=400), amount_usd=180, merchant='M-1011',
      pay_method='信用卡', shipping_country='PH', billing_country='PH')
craft('C17_放行10分F4', buyer=dict(register_days=300), amount_usd=140, merchant='M-1001',
      pay_method='信用卡', shipping_country='DE', billing_country='FR')
craft('C18_放行15分F3', reg_days=5, life=2, o24=1, amount_usd=320, merchant='M-1005',
      pay_method='信用卡', shipping_country='US', billing_country='US')
craft('C19_放行10分F9', buyer=dict(register_days=200, night_orders_24h=3),
      amount_usd=75, merchant='M-1008', pay_method='PayPal', shipping_country='US', billing_country='US',
      order_ts=datetime(2025,10,29,5,50))
craft('C20_放行10分F6', buyer=dict(register_days=250), amount_usd=60, merchant='M-1001',
      pay_method='预付卡', shipping_country='US', billing_country='US')
craft('C21_放行10分F4', buyer=dict(register_days=180), amount_usd=70, merchant='M-1006',
      pay_method='信用卡', shipping_country='AU', billing_country='NZ' if False else 'US')
craft('C22_放行20分F10', buyer=dict(register_days=220), amount_usd=85, merchant='M-1011',
      pay_method='信用卡', shipping_country='US', billing_country='US', ip_distinct_buyers_24h=5)
# C23 F1+F6=30 放行
craft('C23_放行30分', buyer=dict(register_days=90), amount_usd=800, merchant='M-1013',
      pay_method='预付卡', shipping_country='US', billing_country='US')
# C24 F2单独=25 放行(orders_24h恰好5边界)
craft('C24_放行25分F2边界', buyer=dict(register_days=260, orders_24h=5),
      amount_usd=100, merchant='M-1002', pay_method='信用卡', shipping_country='US', billing_country='US')
# C25 金额恰为3×中位数 → F1不触发(>)，其余干净 → 0分放行
craft('C25_放行0分金额边界', buyer=dict(register_days=500), amount_usd=540.00, merchant='M-1001',
      pay_method='信用卡', shipping_country='US', billing_country='US')
# C26 注册恰好7天 → F3不触发(<7)
craft('C26_放行0分注册边界', reg_days=7, life=1, o24=1, amount_usd=320, merchant='M-1005',
      pay_method='信用卡', shipping_country='US', billing_country='US')
# C27 深夜单恰好3笔 → F9触发(≥3) → 10分放行
craft('C27_放行10分深夜边界', buyer=dict(register_days=150, night_orders_24h=3),
      amount_usd=90, merchant='M-1014', pay_method='信用卡', shipping_country='US', billing_country='US',
      order_ts=datetime(2025,10,28,0,10))
# C28 同IP买家恰好5 → F10触发 → 20分放行
craft('C28_放行20分IP边界', buyer=dict(register_days=170), amount_usd=105, merchant='M-1008',
      pay_method='信用卡', shipping_country='US', billing_country='US', ip_distinct_buyers_24h=5)
# C29 orders_24h恰好4 → F2不触发
craft('C29_放行0分频次边界', buyer=dict(register_days=300, orders_24h=4),
      amount_usd=115, merchant='M-1001', pay_method='信用卡', shipping_country='US', billing_country='US')
# C30 退款率恰好20.0% → F7不触发(>20)
craft('C30_放行0分退款边界', buyer=dict(register_days=400, refund_rate_pct=20.0, refunds_90d=4),
      amount_usd=125, merchant='M-1011', pay_method='信用卡', shipping_country='US', billing_country='US')
# C31 高风险国但金额恰好150 → F8不触发(>150)
craft('C31_放行0分金额国别边界', buyer=dict(register_days=280), amount_usd=150.00, merchant='M-1015',
      pay_method='信用卡', shipping_country='KE', billing_country='KE')
# C32 F7(拒付1笔)单独 → RF-11人工
craft('C32_人工20分拒付', buyer=dict(register_days=500, prior_chargebacks=1, refund_rate_pct=8.0),
      amount_usd=135, merchant='M-1007', pay_method='信用卡', shipping_country='US', billing_country='US')
# C33 设备黑名单 → F5人工
craft('C33_人工30分设备黑名单', buyer=dict(register_days=120), amount_usd=145, merchant='M-1005',
      pay_method='信用卡', device_id=DEV_BLACK[1], shipping_country='US', billing_country='US')
# C34 BIN可疑 → F5人工
craft('C34_人工30分BIN可疑', buyer=dict(register_days=95), amount_usd=155, merchant='M-1011',
      pay_method='信用卡', card_bin=BIN_RISK_PREFIX[2]+'456', shipping_country='US', billing_country='US')
# C35 F5+F4+F8+F9+F10=85 拦截
craft('C35_拦截85分', buyer=dict(register_days=50, orders_24h=3, night_orders_24h=3),
      amount_usd=220, merchant='M-1010', pay_method='PayPal', ip_address=IP_BLACK[2],
      shipping_country='UA', billing_country='US', ip_distinct_buyers_24h=8,
      order_ts=datetime(2025,10,30,2,5))
# C36 F2+F3+F8+F9=65 人工
craft('C36_人工65分', reg_days=4, life=1, o24=6, no24=3, amount_usd=190, merchant='M-1006',
      pay_method='PayPal', shipping_country='GH', billing_country='GH',
      order_ts=datetime(2025,10,27,3,30))
# C37 F1+F2+F7=65 人工
craft('C37_人工65分', buyer=dict(register_days=600, orders_24h=7, prior_chargebacks=1, refund_rate_pct=24.0),
      amount_usd=620, merchant='M-1013', pay_method='信用卡', shipping_country='US', billing_country='US')
# C38 F1+F7+F8+F9+F10=85 拦截
craft('C38_拦截85分', buyer=dict(register_days=180, orders_24h=4, night_orders_24h=3, prior_chargebacks=1, refund_rate_pct=26.0),
      amount_usd=850, merchant='M-1014', pay_method='PayPal', shipping_country='RO', billing_country='RO',
      ip_distinct_buyers_24h=6, order_ts=datetime(2025,10,31,1,45))

# ============ 特征计算与评分 ============
def features_of(t):
    b = BUYERS[t['buyer_id']]; cat = t['category']
    f = {}
    f['F1'] = t['amount_usd'] > cat_threshold(cat)
    f['F2'] = b['orders_24h'] >= 5
    f['F3'] = b['register_days'] < 7 and t['amount_usd'] > 300
    f['F4'] = t['shipping_country'] != t['billing_country']
    bin_hit = any(t['card_bin'].startswith(p) for p in BIN_RISK_PREFIX)
    f['F5'] = (t['ip_address'] in IP_BLACK) or (t['device_id'] in DEV_BLACK) or bin_hit
    f['F6'] = t['pay_method'] == '预付卡'
    f['F7'] = (b['prior_chargebacks'] >= 1) or (b['refund_rate_pct'] > 20.0)
    f['F8'] = (t['shipping_country'] in HIGH_RISK_CTRY) and (t['amount_usd'] > 150)
    f['F9'] = (t['hour_utc'] <= 6) and (b['night_orders_24h'] >= 3)
    f['F10'] = t['ip_distinct_buyers_24h'] >= 5
    return f

def score_of(f):
    s = sum(W_[k] for k, v in f.items() if v)
    return min(s, SCORE_CAP)

def action_of(f, score):
    if score >= LV_BLOCK: return '自动拦截'
    if score >= LV_REVIEW or f['F5'] or f['F7']: return '人工审核'
    return '放行'

for t in TXNS:
    t['features'] = features_of(t)
    t['score'] = score_of(t['features'])
    t['action'] = action_of(t['features'], t['score'])

TXNS.sort(key=lambda x: x['txn_id'])
N = len(TXNS)
tot_amt = round(sum(t['amount_usd'] for t in TXNS), 2)
by_action = {}
for t in TXNS: by_action.setdefault(t['action'], []).append(t)
act_stat = {a: (len(v), round(sum(t['amount_usd'] for t in v),2)) for a, v in by_action.items()}
feat_stat = {}
for code, name, _, _ in FEATURES:
    hit = [t for t in TXNS if t['features'][code]]
    feat_stat[code] = dict(name=name, n=len(hit), amt=round(sum(t['amount_usd'] for t in hit),2),
                           buyers=len({t['buyer_id'] for t in hit}))
black_n = len([t for t in TXNS if t['features']['F5']])
highrisk_n = len([t for t in TXNS if t['action'] in ('自动拦截','人工审核')])
uniq_risk_buyers = len({t['buyer_id'] for t in TXNS if t['action'] in ('自动拦截','人工审核')})
edge = [t['txn_id'] for t in TXNS if t.get('craft_tag','').startswith(('C25','C26','C29','C30','C31','C24','C27','C28'))]

# ============ 附件01 交易流水 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '交易流水'
hdr = ['txn_id','order_no','merchant_code','merchant_name','category','item_qty','amount_usd',
       'pay_method','card_bin','device_id','ip_address','ip_country','shipping_country',
       'billing_country','order_ts_utc','hour_utc','ip_distinct_buyers_24h','buyer_id']
rows = [[t['txn_id'],t['order_no'],t['merchant'],t['merchant_name'],t['category'],t['item_qty'],
         t['amount_usd'],t['pay_method'],t['card_bin'],t['device_id'],t['ip_address'],t['ip_country'],
         t['shipping_country'],t['billing_country'],t['order_ts'].strftime('%Y-%m-%d %H:%M'),
         t['hour_utc'],t['ip_distinct_buyers_24h'],t['buyer_id']] for t in TXNS]
style_sheet(ws, hdr, rows, [15,15,12,18,8,8,11,9,11,12,14,9,9,9,15,8,10,10],
            '交易流水明细（2025-10-25~10-31，双11前一周）',
            notes=[f'口径：{PLATFORM}全部渠道成交交易{N}笔，金额USD；收货国/账单国为ISO-2码，'
                   '名单命中、特征与评分须按附件03规则由本表+附件02/04自行计算。'],
            warn_col=7)
save_wb(wb, os.path.join(ATT,'附件01_交易流水明细.xlsx'))

# ============ 附件02 买家历史行为库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '买家行为库'
hdr2 = ['buyer_id','register_days','lifetime_orders','orders_90d','orders_24h',
        'night_orders_24h','prior_chargebacks','refunds_90d','refund_rate_pct']
rows2 = [[b['buyer_id'],b['register_days'],b['lifetime_orders'],b['orders_90d'],b['orders_24h'],
          b['night_orders_24h'],b['prior_chargebacks'],b['refunds_90d'],b['refund_rate_pct']]
         for b in sorted(BUYERS.values(), key=lambda x:x['buyer_id'])]
style_sheet(ws, hdr2, rows2, [12,12,14,10,10,14,15,11,15],
            '买家历史行为库（特征计算窗口：订单/深夜单=近24h；退款率=近90天）',
            notes=['口径：register_days=注册至基准日2025-11-01天数；orders_24h=近24h下单数；'
                   'night_orders_24h=其中UTC 0-6点下单数；refund_rate_pct=近90天退款订单占比(%)，'
                   '分母为该买家近90天订单总数。'])
save_wb(wb, os.path.join(ATT,'附件02_买家历史行为库.xlsx'))

# ============ 附件03 风险特征与评分规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险特征规则'
hdr3 = ['feature_code','特征名称','计算公式/判定条件','权重分','说明']
rows3 = [[c,n,f,w,'命中即计入风险评分'] for c,n,f,w in FEATURES]
rows3 += [['RF-11','强制人工审核','F5名单命中 或 F7历史拒付/高退款 任一命中→最低人工审核（即使评分<40）','—','优先级高于评分分级'],
          ['LV-01','自动拦截','风险评分≥70','—','拦截并通知商家/买家'],
          ['LV-02','人工审核','40≤评分<70，或RF-11触发','—','转人工审核队列，48h内处置'],
          ['LV-03','放行','评分<40且RF-11未触发','—','正常履约']]
style_sheet(ws, hdr3, rows3, [12,16,52,8,34],
            '交易风险特征与评分规则（RF-01~10/权重/LV-01~03/RF-11）',
            notes=[f'口径：风险评分=Σ命中特征权重，封顶{SCORE_CAP}分；类目中位数：快消{CAT_MEDIAN["快消"]}/'
                   f'大件{CAT_MEDIAN["大件"]}/家居{CAT_MEDIAN["家居"]}/服饰{CAT_MEDIAN["服饰"]}/玩具{CAT_MEDIAN["玩具"]}，'
                   'F1阈值=3×中位数；判定边界为开区间/闭区间按公式原文（>、≥、<、≤以公式为准）。'])
ws2 = wb.create_sheet('类目金额基线')
rows3b = [[c, CAT_MEDIAN[c], cat_threshold(c), f'>{cat_threshold(c)}'] for c in ['快消','大件','家居','服饰','玩具']]
style_sheet(ws2, ['category','类目中位数USD','F1触发阈值(3×中位数)','F1判定'], rows3b, [10,14,20,14],
            '类目金额基线（F1金额偏离判定基准）')
save_wb(wb, os.path.join(ATT,'附件03_交易风险特征与评分规则.xlsx'))

# ============ 附件04 黑名单与可疑名单库 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'IP黑名单'
style_sheet(ws, ['list_type','value','source','added_date'],
            [['IP黑名单',ip,'风控运营','2025-10-20'] for ip in IP_BLACK],
            [10,16,12,12], 'IP黑名单（近30天欺诈关联IP）')
ws2 = wb.create_sheet('设备黑名单')
style_sheet(ws2, ['list_type','value','source','added_date'],
            [['设备黑名单',d,'设备指纹引擎','2025-10-18'] for d in DEV_BLACK],
            [10,16,14,12], '设备指纹黑名单')
ws3 = wb.create_sheet('卡BIN可疑段')
style_sheet(ws3, ['list_type','bin_prefix','card_scheme','risk_note'],
            [['BIN可疑段',p,'多品牌','近30天拒付率>15%'] for p in BIN_RISK_PREFIX],
            [10,12,10,20], '卡BIN可疑段（前6位前缀匹配）')
ws4 = wb.create_sheet('高风险收货国')
style_sheet(ws4, ['iso2','country','risk_level','note'],
            [['高风险收货国',c,CTRY_NAME[c],'近90天欺诈率高于基线3倍'] for c in HIGH_RISK_CTRY],
            [10,8,14,26], '高风险收货国家/地区名单（F8判定依据）')
save_wb(wb, os.path.join(ATT,'附件04_黑名单与可疑名单库.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '风险特征明细'
hdrD = ['txn_id','order_no','merchant_name','category','amount_usd','buyer_id',
        'F1金额偏离','F2高频下单','F3新客大额','F4收货地不一致','F5名单命中','F6预付卡',
        'F7历史拒付','F8高风险国','F9深夜批量','F10同IP多买家','risk_score','处置动作','命中特征']
rowsD = []
for t in sorted(TXNS, key=lambda x:(x['action']!='自动拦截', x['action']!='人工审核', -x['score'])):
    f = t['features']; hits = '+'.join(k for k in ['F1','F2','F3','F4','F5','F6','F7','F8','F9','F10'] if f[k]) or '无'
    rowsD.append([t['txn_id'],t['order_no'],t['merchant_name'],t['category'],t['amount_usd'],t['buyer_id'],
                  '是' if f['F1'] else '否','是' if f['F2'] else '否','是' if f['F3'] else '否',
                  '是' if f['F4'] else '否','是' if f['F5'] else '否','是' if f['F6'] else '否',
                  '是' if f['F7'] else '否','是' if f['F8'] else '否','是' if f['F9'] else '否',
                  '是' if f['F10'] else '否',t['score'],t['action'],hits])
warn_rows = {i+1 for i,t in enumerate(sorted(TXNS, key=lambda x:(x['action']!='自动拦截', x['action']!='人工审核', -x['score']))) if t['action']=='自动拦截'}
style_sheet(ws, hdrD, rowsD, [15,15,16,8,10,10,9,9,9,11,9,9,10,10,10,10,9,9,14],
            '交易风险特征提取明细（2025-10-25~10-31）',
            notes=[f'口径：特征/评分按附件03 RF规则由附件01流水+附件02买家库+附件04名单计算；'
                   f'评分=Σ权重封顶100，≥70自动拦截/40-69人工/<40放行；F5或F7命中最低人工(RF-11)。'],
            warn_col=18, warn_rows=warn_rows)

ws2 = wb.create_sheet('特征命中统计')
hdrS = ['feature_code','特征名称','命中笔数','命中交易金额USD','涉及买家数','命中率(占全部交易)','金额占比(占全部交易金额)']
rowsS = []
for code,name,_,_ in FEATURES:
    st = feat_stat[code]
    rowsS.append([code,name,st['n'],st['amt'],st['buyers'],
                  f"{st['n']/N*100:.1f}%（分母=全部{N}笔交易）",
                  f"{st['amt']/tot_amt*100:.1f}%（分母=全部交易金额{usd(tot_amt)}）"])
style_sheet(ws2, hdrS, rowsS, [12,16,9,14,10,22,30],
            '特征命中统计（命中率/金额占比分母均为全部交易）')

ws3 = wb.create_sheet('分级处置汇总')
hdrA = ['处置动作','交易笔数','交易金额USD','占全部交易笔数','占全部交易金额','处置规则']
rowsA = [[a, act_stat[a][0], act_stat[a][1],
          f"{act_stat[a][0]/N*100:.1f}%（分母={N}笔）",
          f"{act_stat[a][1]/tot_amt*100:.1f}%（分母={usd(tot_amt)}）",
          {'自动拦截':'LV-01 评分≥70','人工审核':'LV-02 40≤评分<70或RF-11','放行':'LV-03 评分<40且RF-11未触发'}[a]]
         for a in ['自动拦截','人工审核','放行'] if a in act_stat]
style_sheet(ws3, hdrA, rowsA, [10,9,14,18,26,34],
            '风险分级处置汇总（2025-10-25~10-31）',
            notes=[f'名单命中(F5)交易{black_n}笔；进入人工/拦截队列交易{highrisk_n}笔、'
                   f'涉及去重买家{uniq_risk_buyers}个；边界案例见口径说明。'])

ws4 = wb.create_sheet('口径说明')
notes4 = [
 '口径1·评分：risk_score=Σ命中特征权重(F1~F10)封顶100；等级：≥70自动拦截、40-69人工审核、<40放行；RF-11强制规则：F5名单命中或F7历史拒付/高退款任一命中→最低人工审核。',
 '口径2·边界判定：F1金额>3×类目中位数(严格大于，恰等于不触发)；F2 orders_24h≥5(含5)；F3 register_days<7且金额>300；F7 refund_rate>20%(恰20%不触发)或prior_chargebacks≥1；F8高风险国且金额>150(恰150不触发)；F9 hour∈[0,6]且night_orders_24h≥3；F10 ip_distinct_buyers_24h≥5(含5)。',
 '口径3·分母声明：命中率=命中笔数/全部交易笔数；金额占比=命中交易金额/全部交易金额USD；涉及买家数=去重buyer_id计数。',
 f'口径4·基准日：特征计算基准日2025-11-01；交易窗口2025-10-25~10-31；金额币种USD。',
 f'口径5·名单来源：IP/设备/BIN/高风险国名单以附件04为准，前缀匹配规则见附件03；名单外数据不判命中。',
]
for i, n in enumerate(notes4, 1):
    ws4.cell(i, 1, n).alignment = W.WRAP
    ws4.cell(i, 1).font = W.NOTE_FONT
    ws4.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
    ws4.row_dimensions[i].height = 30
for j, w in enumerate([6]*6, 1): ws4.column_dimensions[W.get_column_letter(j)].width = w
ws4.column_dimensions['A'].width = 120
save_wb(wb, os.path.join(DEL,'交易风险特征提取报告.xlsx'))

# ============ derived ============
derived = dict(
    n_txns=N, tot_amt=tot_amt, act_stat={a:{'n':v[0],'amt':v[1]} for a,v in act_stat.items()},
    feat_stat={c:{'n':s['n'],'amt':s['amt'],'buyers':s['buyers']} for c,s in feat_stat.items()},
    black_n=black_n, highrisk_n=highrisk_n, uniq_risk_buyers=uniq_risk_buyers,
    n_buyers=len(BUYERS), edge=edge, craft_tags=CRAFT,
    level_counts={a: act_stat[a][0] for a in act_stat},
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('txns:', N, 'buyers:', len(BUYERS), 'tot_amt:', tot_amt)
print('actions:', {a:(v[0],v[1]) for a,v in act_stat.items()})
print('black_n:', black_n, 'highrisk:', highrisk_n, 'uniq_buyers:', uniq_risk_buyers)
print('feat n:', {c:s['n'] for c,s in feat_stat.items()})
print('edge:', edge)
