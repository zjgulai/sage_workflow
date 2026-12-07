#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037476782165796 · 交易反欺诈工作流 > 提取交易风险特征（P1，meta_hit=true）

场景：棉朵BloomBaby 双11大促专项交易特征工程（区别于同 s3 姊妹题的常规期全量口径）。
主线：大额波动正常化口径（F1 用「大促活动基线」而非「日常基线」）+ 预售定金/直播间引流
订单特征（F11/F12）+ 峰值期名单更新机制（V1/V2/V3 生效时点匹配）+ 与常规口径的差异判例
（哪些阈值临时调整、哪些不得放松）。

时间口径：
- 交易窗口 = 2025-11-01 ~ 2025-11-11（双11大促期，含首尾）
- 统计基准日 = 2025-11-12（特征提取基准日）
- 峰值日 = 2025-11-10 ~ 11-11（F2 频次阈值临时上调至≥8，常规日≥5）
- 名单版本：V1 生效 2025-10-25 起（覆盖全窗口）、V2 生效 2025-11-06 起、V3 生效 2025-11-10 起；
  名单只增不减，订单按其时间戳匹配当时生效版本
- 金额口径：人民币元（实付金额 paid_amount；预售定金=定金实付、预售尾款=尾款实付）

特征 F1~F12（附件03）+ 评分封顶100 + LV分级（≥70拦截/40-69人工/<40放行）
+ RF-11（F5或F7→最低人工）+ RF-12（F11→最低人工，大促专项新增，峰值期不得豁免）。

产出：attachments/ 5 份 xlsx + deliverables/ 1 份 xlsx + tmp/stats.json。
所有关键数字均由明细重算，不硬编码。
"""
import json
import os
import random
import sys
from datetime import datetime

import openpyxl
from openpyxl.styles import Font

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037476782165796"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

rng = random.Random(20251112)
BRAND = "棉朵BloomBaby"
D0, D1 = datetime(2025, 11, 1), datetime(2025, 11, 11, 23, 59)
PEAK0 = datetime(2025, 11, 10)  # 峰值日起点：F2 阈值临时上调至≥8

# ============ 类目与金额基线（附件05，规则参数） ============
# daily_med=日常基线中位数(元, 2025-09~10平日分布)；act_med=大促活动基线中位数(元, 双11活动期分布)
# dep_med=预售定金基线中位数(元, 2024双11预售定金分布)；F1阈值=3×act_med，F11阈值=3×dep_med
CATS = {
    "纸尿裤":   {"daily": 85,  "act": 132, "dep": 12},
    "奶粉":     {"daily": 258, "act": 402, "dep": 42},
    "辅食":     {"daily": 56,  "act": 88,  "dep": 9},
    "洗护":     {"daily": 72,  "act": 118, "dep": 11},
    "玩具":     {"daily": 118, "act": 192, "dep": 18},
    "出行装备": {"daily": 428, "act": 705, "dep": 75},
}
CAT_LIST = list(CATS)


def f1_thr(cat):
    return CATS[cat]["act"] * 3


def f11_thr(cat):
    return CATS[cat]["dep"] * 3


# ============ 商家池（类目固定映射） ============
MCH = [
    ("M-1001", "棉朵纸尿裤旗舰", "纸尿裤"), ("M-1002", "漫步婴品专营", "纸尿裤"),
    ("M-1003", "金装奶粉自营", "奶粉"), ("M-1011", "喂哺研究所", "奶粉"),
    ("M-1004", "宝贝辅食屋", "辅食"), ("M-1012", "小葵辅食店", "辅食"),
    ("M-1005", "安蓓洗护专营", "洗护"), ("M-1013", "婴肌洗护馆", "洗护"),
    ("M-1006", "乐乐玩具屋", "玩具"), ("M-1014", "童趣玩具店", "玩具"),
    ("M-1010", "安途出行馆", "出行装备"), ("M-1015", "贝贝出行甄选", "出行装备"),
]
MCH_NAME = {m[0]: m[1] for m in MCH}
CAT_OF = {m[0]: m[2] for m in MCH}

CHANNELS = ["天猫旗舰店", "京东自营", "抖音直播间", "快手直播间", "私域小程序", "线下门店", "跨境站点"]
LIVE_CH = {"抖音直播间", "快手直播间"}
PRE_CH = {"天猫旗舰店", "京东自营", "私域小程序", "跨境站点"}  # 可付预售定金/尾款的渠道

# ============ 名单库与峰值名单版本机制（附件04） ============
# 每条名单值记录首次生效版本；V1=2025-10-25起(覆盖全窗口) V2=2025-11-06起 V3=2025-11-10起
VERSION_START = {"V1": datetime(2025, 10, 25), "V2": datetime(2025, 11, 6), "V3": datetime(2025, 11, 10)}
IP_LIST = {
    "203.0.113.44": "V1", "203.0.113.87": "V1", "198.51.100.23": "V1", "192.0.2.156": "V1",
    "203.0.113.201": "V2", "198.51.100.77": "V2",
    "192.0.2.240": "V3", "203.0.113.9": "V3", "198.51.100.31": "V3",
}
DEV_LIST = {
    "DEV-PK-1001": "V1", "DEV-PK-1002": "V1", "DEV-PK-1003": "V1",
    "DEV-PK-2001": "V2", "DEV-PK-2002": "V2",
    "DEV-PK-3001": "V3", "DEV-PK-3002": "V3", "DEV-PK-3003": "V3",
}
BIN_LIST = {
    "356600": "V1", "537872": "V1",
    "404942": "V2", "518798": "V2",
    "379240": "V3", "486234": "V3",
}
HIGH_RISK_CTRY = ["VN", "NG", "CO", "UA", "GH", "RO", "PH", "KE"]
CTRY_NAME = {"CN": "中国", "US": "美国", "CA": "加拿大", "GB": "英国", "DE": "德国", "FR": "法国",
             "AU": "澳大利亚", "JP": "日本", "SG": "新加坡", "HK": "中国香港", "TW": "中国台湾",
             "VN": "越南", "NG": "尼日利亚", "CO": "哥伦比亚", "UA": "乌克兰", "GH": "加纳",
             "RO": "罗马尼亚", "PH": "菲律宾", "KE": "肯尼亚"}

SAFE_BIN = ["622202", "621700", "622588", "436742", "520000", "370999", "622155", "601428"]
PAY_W = [("微信支付", 45), ("支付宝", 30), ("云闪付", 12), ("银行卡", 8), ("预付卡", 5)]

# ============ 特征定义（附件03）：code, 名称, 公式, 权重 ============
FEATURES = [
    ("F1", "活动基线金额偏离", "订单实付金额 > 3×类目大促活动基线中位数（纸尿裤396/奶粉1206/辅食264/洗护354/玩具576/出行装备2115）", 20),
    ("F2", "高频下单", "买家近24h下单数≥阈值：常规大促日(11-01~11-09)≥5，峰值日(11-10~11-11)临时≥8", 25),
    ("F3", "新客大额", "注册<7天 且 实付金额>¥500（活动口径；常规口径¥300见附件05）", 15),
    ("F4", "收货地不一致", "收货国≠账单国", 10),
    ("F5", "峰值名单命中", "IP/设备/卡BIN前6位命中当时生效名单版本（V1/V2/V3按订单时间匹配）", 30),
    ("F6", "预付卡支付", "支付方式=预付卡", 10),
    ("F7", "历史拒付/高退款", "历史拒付≥1笔 或 近90天退款率>20%", 20),
    ("F8", "高风险收货国", "收货国∈高风险名单 且 实付金额>¥150（峰值期阈值不放松）", 15),
    ("F9", "深夜批量下单", "订单时刻∈0:00~6:59 且 买家近24h深夜单≥3", 10),
    ("F10", "同IP多买家", "同IP近24h关联买家≥5", 20),
    ("F11", "预售定金异常", "订单类型=预售定金 且 定金实付金额>3×类目定金基线中位数（纸尿裤36/奶粉126/辅食27/洗护33/玩具54/出行装备225）", 10),
    ("F12", "直播引流高频", "下单渠道∈{抖音直播间,快手直播间} 且 买家近24h直播引流订单数≥3", 15),
]
W_ = {f[0]: f[3] for f in FEATURES}
SCORE_CAP = 100
LV_BLOCK, LV_REVIEW = 70, 40


def f2_threshold(ts):
    return 8 if ts >= PEAK0 else 5


def ver_active(ver, ts):
    return ts >= VERSION_START[ver]


def f5_hit(t):
    ts = t["order_ts"]
    ip = t["ip_address"]
    if ip in IP_LIST and ver_active(IP_LIST[ip], ts):
        return True, f"IP黑名单({IP_LIST[ip]})"
    dv = t["device_id"]
    if dv in DEV_LIST and ver_active(DEV_LIST[dv], ts):
        return True, f"设备黑名单({DEV_LIST[dv]})"
    b6 = t["card_bin"][:6]
    if b6 in BIN_LIST and ver_active(BIN_LIST[b6], ts):
        return True, f"BIN可疑段({BIN_LIST[b6]})"
    return False, ""


def features_of(t):
    b = BUYERS[t["buyer_id"]]
    cat = t["category"]
    f = {}
    f["F1"] = t["paid_amount"] > f1_thr(cat)
    f["F2"] = b["orders_24h"] >= f2_threshold(t["order_ts"])
    f["F3"] = b["register_days"] < 7 and t["paid_amount"] > 500
    f["F4"] = t["shipping_country"] != t["billing_country"]
    f["F5"], t["f5_via"] = f5_hit(t)
    f["F6"] = t["pay_method"] == "预付卡"
    f["F7"] = (b["prior_chargebacks"] >= 1) or (b["refund_rate_pct"] > 20.0)
    f["F8"] = (t["shipping_country"] in HIGH_RISK_CTRY) and (t["paid_amount"] > 150)
    f["F9"] = (0 <= t["order_ts"].hour <= 6) and (b["night_orders_24h"] >= 3)
    f["F10"] = t["ip_distinct_buyers_24h"] >= 5
    f["F11"] = (t["order_type"] == "预售定金") and (t["paid_amount"] > f11_thr(cat))
    f["F12"] = (t["channel"] in LIVE_CH) and (b["live_orders_24h"] >= 3)
    return f


def score_of(f):
    return min(sum(W_[k] for k, v in f.items() if v), SCORE_CAP)


def action_of(f, score):
    # RF-11: F5名单命中 或 F7历史拒付/高退款 → 最低人工审核；RF-12: F11预售定金异常 → 最低人工审核
    if score >= LV_BLOCK:
        return "自动拦截"
    if score >= LV_REVIEW or f["F5"] or f["F7"] or f["F11"]:
        return "人工审核"
    return "放行"


# ============ 买家与交易容器 ============
BUYERS = {}
TXNS = []
seq = 0
craft_seq = 0

# 现货/直播引流 实付金额区间（元，大促期右移后分布；均低于3×活动基线中位数）
FULL_RANGE = {
    "纸尿裤": (55, 330), "奶粉": (160, 980), "辅食": (30, 200),
    "洗护": (40, 290), "玩具": (55, 460), "出行装备": (260, 1750),
}
DEP_RANGE = {  # 预售定金实付区间（均低于3×定金基线中位数）
    "纸尿裤": (6, 24), "奶粉": (20, 80), "辅食": (4, 20),
    "洗护": (5, 28), "玩具": (7, 45), "出行装备": (28, 150),
}
TAIL_RANGE = {  # 预售尾款实付区间
    "纸尿裤": (45, 300), "奶粉": (130, 880), "辅食": (26, 180),
    "洗护": (35, 260), "玩具": (48, 420), "出行装备": (230, 1580),
}


def safe_ip():
    while True:
        ip = f"{rng.randint(11,223)}.{rng.randint(0,255)}.{rng.randint(0,255)}.{rng.randint(1,254)}"
        if ip not in IP_LIST:
            return ip


def rand_ts():
    # 大促期内随机时间；11-10/11-11 峰值日权重更高（两日权重占比约 27%）
    day = rng.choices(range(1, 12), weights=[6, 6, 6, 6, 7, 7, 7, 8, 9, 11, 11])[0]
    return datetime(2025, 11, day, rng.randint(0, 23), rng.randint(0, 59))


def add_txn(**kw):
    global seq
    seq += 1
    t = dict(
        txn_id=f"TXN-{seq:05d}", order_no=f"MD-{seq:06d}",
        buyer_id="", channel="天猫旗舰店", merchant="M-1003",
        order_type="现货", goods_amount=0.0, paid_amount=0.0, item_qty=1,
        pay_method="微信支付", card_bin=rng.choice(SAFE_BIN),
        device_id=f"DEV-{rng.randint(1000,9999):04d}",
        ip_address=safe_ip(), ip_country="CN",
        shipping_country="CN", billing_country="CN",
        order_ts=datetime(2025, 11, 5, 14, 30),
        ip_distinct_buyers_24h=2, craft_tag="",
    )
    t.update(kw)
    t["merchant_name"] = MCH_NAME[t["merchant"]]
    t["category"] = kw.get("category") or CAT_OF[t["merchant"]]
    if not t["goods_amount"]:
        # 定金单按15%定金率反推商品总价；尾款单按85%尾款率反推；现货/直播=实付
        if t["order_type"] == "预售定金":
            t["goods_amount"] = round(t["paid_amount"] / 0.15, 2)
        elif t["order_type"] == "预售尾款":
            t["goods_amount"] = round(t["paid_amount"] / 0.85, 2)
        else:
            t["goods_amount"] = t["paid_amount"]
    t["paid_amount"] = round(t["paid_amount"], 2)
    t["goods_amount"] = round(t["goods_amount"], 2)
    t["order_ts"] = t["order_ts"] if isinstance(t["order_ts"], datetime) else datetime.strptime(t["order_ts"], "%Y-%m-%d %H:%M")
    t["hour"] = t["order_ts"].hour
    TXNS.append(t)
    return t


def new_buyer(bid, **kw):
    b = dict(
        buyer_id=bid, register_days=rng.randint(30, 1500), lifetime_orders=rng.randint(5, 150),
        orders_90d=rng.randint(1, 25), orders_24h=rng.randint(0, 4),
        night_orders_24h=rng.randint(0, 2), live_orders_24h=rng.randint(0, 2),
        prior_chargebacks=0, refunds_90d=rng.randint(0, 3), refund_rate_pct=round(rng.uniform(1.0, 15.0), 1),
    )
    b.update(kw)
    BUYERS[bid] = b
    return b


def craft(tag, profile=None, buyer_id=None, **kw):
    global craft_seq
    craft_seq += 1
    bid = buyer_id or f"B-C{craft_seq:02d}"
    prof = dict(register_days=365, lifetime_orders=40, orders_90d=8,
                orders_24h=1, night_orders_24h=0, live_orders_24h=0,
                prior_chargebacks=0, refunds_90d=0, refund_rate_pct=5.0)
    if profile:
        prof.update(profile)
    if bid in BUYERS:
        BUYERS[bid].update(prof)
    else:
        BUYERS[bid] = dict(buyer_id=bid, **prof)
    return add_txn(buyer_id=bid, craft_tag=tag, **kw)


# ============ 噪声买家（干净画像：orders_24h≤4/no24≤2/live≤2/reg≥30/cb=0/rr≤15） ============
NOISE_BUYERS = 125
for i in range(1, NOISE_BUYERS + 1):
    new_buyer(f"B-{i:04d}")
noise_ids = [f"B-{i:04d}" for i in range(1, NOISE_BUYERS + 1)]

# ============ 噪声交易 ~155 笔 ============
CAT_W = [0.22, 0.20, 0.15, 0.15, 0.13, 0.15]
N_NOISE = 155
for _ in range(N_NOISE):
    cat = rng.choices(CAT_LIST, weights=CAT_W)[0]
    ch = rng.choice(CHANNELS)
    bid = rng.choice(noise_ids)
    ts = rand_ts()
    if ch in LIVE_CH:
        otype = "直播引流"
        lo, hi = FULL_RANGE[cat]
    elif ts >= datetime(2025, 11, 9) and rng.random() < 0.30:
        otype = "预售尾款"   # 11-09~11-11 付尾款期
        lo, hi = TAIL_RANGE[cat]
    elif ts <= datetime(2025, 11, 8) and rng.random() < 0.22:
        otype = "预售定金"   # 11-01~11-08 付定期
        lo, hi = DEP_RANGE[cat]
    else:
        otype = "现货"
        lo, hi = FULL_RANGE[cat]
    paid = round(rng.uniform(lo, hi), 2)
    # 高风险国噪声单金额压到150以下（不触发F8）
    ship = "CN"
    if rng.random() < 0.05:
        ship = rng.choice(["US", "GB", "DE", "AU", "JP", "SG"])
    bill = ship if rng.random() < 0.94 else rng.choice([c for c in ["CN", "US", "GB", "DE", "AU", "JP", "SG", "HK", "TW"] if c != ship])
    # 高风险国噪声单仅落在小额交易上（paid≤150 不触发F8），大额高风险单由构造案例覆盖
    if rng.random() < 0.04 and paid <= 150:
        ship = rng.choice(HIGH_RISK_CTRY)
        bill = ship if rng.random() < 0.9 else "CN"
    mch = rng.choice([m for m in MCH if m[2] == cat])[0]
    pm = rng.choices([p for p, _ in PAY_W], weights=[w for _, w in PAY_W])[0]
    add_txn(buyer_id=bid, channel=ch, merchant=mch, order_type=otype,
            paid_amount=paid, item_qty=rng.choice([1, 1, 1, 2, 3]),
            pay_method=pm, order_ts=ts,
            shipping_country=ship, billing_country=bill,
            ip_distinct_buyers_24h=rng.choices([1, 2, 3, 4], weights=[30, 30, 25, 15])[0])

# ============ 构造案例（判例与边界，画像/字段精确控制） ============
def T(m, d, h=14, mi=30):
    return datetime(2025, m, d, h, mi)


# ----- 拦截组（score≥70） -----
craft("K01_拦截70分名单+金额+拒付", profile=dict(prior_chargebacks=1),
      paid_amount=1250.0, order_ts=T(11, 3, 15), ip_address="203.0.113.44")
# F5(V1 IP)+F1(奶粉1250>1206)+F7(cb1)=30+20+20=70

craft("K02_拦截75分名单+频次+拒付", profile=dict(orders_24h=6, prior_chargebacks=2, refund_rate_pct=25.0),
      paid_amount=260.0, order_ts=T(11, 7, 10), device_id="DEV-PK-2001")
# F5(V2设备11-07生效)+F2(6≥5非峰值)+F7=30+25+20=75

craft("K03_拦截90分名单+定金+直播+地+卡+高风险",
      profile=dict(orders_24h=3, live_orders_24h=4),
      channel="快手直播间", order_type="预售定金", paid_amount=200.0, goods_amount=1250.0,
      order_ts=T(11, 10, 20), ip_address="192.0.2.240", shipping_country="VN", billing_country="CN",
      pay_method="预付卡")
# F5(V3 IP 11-10)+F11(奶粉定金200>126)+F12(快手&live4)+F4(VN≠CN)+F6+F8(VN&200>150)=90

craft("K04_拦截80分频次+拒付+金额+高风险", profile=dict(orders_24h=8, prior_chargebacks=1),
      merchant="M-1010", paid_amount=2200.0, order_ts=T(11, 5, 16),
      shipping_country="PH", billing_country="PH")
# 出行 F1(2200>2115)+F2(8≥5非峰值)+F7+F8(PH)=20+25+20+15=80

craft("K05_拦截85分金额+拒付+高风险+深夜+同IP", profile=dict(prior_chargebacks=1, refund_rate_pct=22.0,
      night_orders_24h=4), paid_amount=1300.0, order_ts=T(11, 4, 2, 30),
      shipping_country="KE", billing_country="KE", ip_distinct_buyers_24h=6)
# F1奶粉+F7+F8(KE)+F9(hour2,no24=4)+F10(6)=20+20+15+10+20=85

craft("K06_拦截85分名单+地+高风险+深夜+同IP", profile=dict(night_orders_24h=3),
      paid_amount=250.0, order_ts=T(11, 11, 3), card_bin="379240123456",
      shipping_country="UA", billing_country="US", ip_distinct_buyers_24h=8)
# F5(BIN 379240 V3峰值)+F4(UA≠US)+F8(UA)+F9(hour3,no24=3)+F10(8)=30+10+15+10+20=85

craft("K07_拦截100分", profile=dict(register_days=5, orders_24h=7, prior_chargebacks=1),
      merchant="M-1001", paid_amount=600.0, order_ts=T(11, 6, 11), ip_distinct_buyers_24h=6)
# 纸尿裤 F1(600>396)+F3(reg5&600>500)+F2(7≥5非峰值)+F7+F10=20+15+25+20+20=100

craft("K08_拦截70分名单+直播+新客+预付卡",
      profile=dict(register_days=4, live_orders_24h=3),
      channel="抖音直播间", order_type="直播引流", paid_amount=550.0,
      order_ts=T(11, 8, 19), ip_address="198.51.100.77", pay_method="预付卡")
# F5(V2 IP)+F12(抖音&live3)+F3(reg4&550>500)+F6=30+15+15+10=70

# ----- 人工组（40≤score<70 或 RF-11/RF-12） -----
craft("K09_人工60分", profile=dict(orders_24h=5),
      paid_amount=1250.0, order_ts=T(11, 5, 9), shipping_country="VN", billing_country="VN")
# F1奶粉+F2(5≥5)+F8(VN)=20+25+15=60

craft("K10_人工55分", profile=dict(prior_chargebacks=1),
      merchant="M-1004", paid_amount=200.0, order_ts=T(11, 3, 13),
      shipping_country="CO", billing_country="FR", pay_method="预付卡")
# F7+F4(CO≠FR)+F8(CO&200>150)+F6=20+10+15+10=55

craft("K11_人工55分", profile=dict(orders_24h=6, night_orders_24h=4),
      paid_amount=160.0, order_ts=T(11, 4, 4, 30), ip_distinct_buyers_24h=6)
# F10(6)+F2(6≥5)+F9(hour4,no24=4)=20+25+10=55

craft("K12_人工45分", profile=dict(register_days=6),
      merchant="M-1006", paid_amount=620.0, order_ts=T(11, 2, 15), pay_method="预付卡")
# 玩具 F1(620>576)+F3(reg6&620>500)+F6=20+15+10=45

craft("K13_人工45分", profile=dict(night_orders_24h=3),
      paid_amount=180.0, order_ts=T(11, 1, 1, 15),
      shipping_country="GH", billing_country="US", pay_method="预付卡")
# F4(GH≠US)+F6+F8(GH&180>150)+F9(hour1,no24=3)=10+10+15+10=45

craft("K14_人工40分边界", paid_amount=1250.0, order_ts=T(11, 6, 12),
      shipping_country="AU", billing_country="US", pay_method="预付卡")
# F1奶粉+F4(AU≠US)+F6=20+10+10=40

craft("K15_人工40分黑名单", paid_amount=88.0, order_ts=T(11, 7, 10),
      device_id="DEV-PK-1002", pay_method="预付卡")
# F5(V1设备)+F6=30+10=40

craft("K16_人工45分", profile=dict(orders_24h=5),
      paid_amount=110.0, order_ts=T(11, 8, 11), ip_distinct_buyers_24h=5)
# F2(5≥5)+F10(5≥5)=25+20=45

craft("K17_人工55分", profile=dict(register_days=3, live_orders_24h=4),
      channel="快手直播间", order_type="直播引流", paid_amount=540.0,
      order_ts=T(11, 5, 20), shipping_country="VN", billing_country="CN")
# F12(快手&live4)+F3(reg3&540>500)+F8(VN)+F4(VN≠CN)=15+15+15+10=55

craft("K18_人工65分", profile=dict(refund_rate_pct=22.0, night_orders_24h=3),
      merchant="M-1010", paid_amount=2200.0, order_ts=T(11, 9, 5),
      shipping_country="UA", billing_country="UA")
# 出行 F1+F7(rr22)+F8(UA)+F9(hour5,no24=3)=20+20+15+10=65

craft("K19_人工65分", profile=dict(register_days=4, orders_24h=8, night_orders_24h=3),
      paid_amount=600.0, order_ts=T(11, 5, 0, 10), shipping_country="KE", billing_country="KE")
# F2(8≥5)+F3(reg4&600>500)+F8(KE)+F9(hour0,no24=3)=25+15+15+10=65

craft("K20_人工65分", profile=dict(orders_24h=7, prior_chargebacks=1, refund_rate_pct=24.0),
      paid_amount=1300.0, order_ts=T(11, 2, 14))
# F1奶粉+F2(7≥5)+F7=20+25+20=65

# ----- 强制规则组（RF-11/RF-12，score<40仍人工） -----
craft("K21_人工30分RF11_IP黑名单", paid_amount=95.0, order_ts=T(11, 4, 10),
      ip_address="203.0.113.87")
# F5(V1 IP) score30 → RF-11 人工

craft("K22_人工20分RF11_历史拒付", profile=dict(prior_chargebacks=1),
      merchant="M-1005", paid_amount=95.0, order_ts=T(11, 6, 10))
# F7 score20 → RF-11 人工

craft("K23_人工10分RF12_预售定金异常", order_type="预售定金", merchant="M-1004",
      paid_amount=60.0, goods_amount=400.0, order_ts=T(11, 3, 10))
# 辅食定金60>27 → F11 score10 → RF-12 人工

# ----- 名单版本判例组 -----
craft("K24_放行0分V2名单生效前", paid_amount=120.0, order_ts=T(11, 5, 10),
      ip_address="203.0.113.201")
# V2 IP 在11-05下单（V1生效）→ F5不命中 → 放行

craft("K25_人工30分V2名单生效后", paid_amount=120.0, order_ts=T(11, 7, 10),
      ip_address="203.0.113.201")
# 同IP在11-07下单（V2生效）→ F5命中 → RF-11 人工

craft("K26_放行0分V3名单生效前", paid_amount=130.0, order_ts=T(11, 9, 10),
      ip_address="198.51.100.31")
# V3 IP 在11-09下单（V2生效）→ F5不命中 → 放行

craft("K27_人工30分V3名单峰值命中", paid_amount=130.0, order_ts=T(11, 11, 10),
      ip_address="198.51.100.31")
# V3 IP 在11-11下单 → F5命中 → RF-11 人工（峰值期不得豁免）

craft("K28_人工30分V1名单峰值沿用", paid_amount=140.0, order_ts=T(11, 10, 10),
      ip_address="192.0.2.156")
# V1 IP 在11-10下单（V3生效期，V1条目只增不减沿用）→ F5命中 → 人工

# ----- 放行组（score<40 且无强制规则） -----
craft("K29_人工45分直播引流", profile=dict(live_orders_24h=4),
      channel="抖音直播间", order_type="直播引流", paid_amount=1300.0,
      order_ts=T(11, 6, 15), shipping_country="DE", billing_country="FR")
# F1奶粉(20)+F12(抖音&live4=15)+F4(DE≠FR=10)=45

craft("K30_放行30分金额+深夜", profile=dict(night_orders_24h=3),
      paid_amount=1300.0, order_ts=T(11, 3, 3))
# F1奶粉+F9(hour3,no24=3)=20+10=30

craft("K31_放行15分高风险国", paid_amount=180.0, order_ts=T(11, 4, 10),
      shipping_country="PH", billing_country="PH")
# F8 alone

craft("K32_放行15分新客大额", profile=dict(register_days=5),
      paid_amount=520.0, order_ts=T(11, 2, 10))
# F3 alone (520>500且<1206)

craft("K33_放行10分深夜", profile=dict(night_orders_24h=3),
      merchant="M-1005", paid_amount=75.0, order_ts=T(11, 5, 5))
# F9 alone (hour5,no24=3)

craft("K34_放行10分预付卡", paid_amount=60.0, order_ts=T(11, 3, 10), pay_method="预付卡")
# F6 alone

craft("K35_放行10分收货地", paid_amount=70.0, order_ts=T(11, 4, 10),
      shipping_country="DE", billing_country="FR")
# F4 alone

craft("K36_放行20分同IP多买家", paid_amount=85.0, order_ts=T(11, 5, 10),
      ip_distinct_buyers_24h=5)
# F10 alone (恰5触发)

craft("K37_放行15分直播引流高频", profile=dict(live_orders_24h=3),
      channel="抖音直播间", order_type="直播引流", paid_amount=200.0, order_ts=T(11, 6, 15))
# F12 alone (live24恰3触发)

craft("K38_放行30分金额+预付卡", merchant="M-1006", paid_amount=620.0,
      order_ts=T(11, 3, 10), pay_method="预付卡")
# 玩具 F1(620>576)+F6=30

# ----- F2 峰值日阈值差异判例（同买家两单） -----
craft("K39_放行25分F2非峰值", buyer_id="B-C40", profile=dict(orders_24h=5),
      paid_amount=100.0, order_ts=T(11, 5, 10))
craft("K40_放行0分F2峰值日不触发", buyer_id="B-C40", profile=dict(orders_24h=5),
      paid_amount=100.0, order_ts=T(11, 11, 10))
# 同一买家 orders_24h=5：11-05下单F2触发(≥5)=25分放行；11-11峰值日阈值≥8不触发=0分放行

craft("K41_放行25分F2峰值日阈值触发", profile=dict(orders_24h=8),
      paid_amount=100.0, order_ts=T(11, 11, 10))
# 峰值日 orders_24h=8≥8 → F2仍触发=25分放行（阈值上调非豁免）

# ----- 边界与差异判例组 -----
craft("K42_放行0分金额恰活动阈值", merchant="M-1001",
      paid_amount=396.00, order_ts=T(11, 5, 10))
# 纸尿裤 396=3×132恰值 → F1不触发(严格>) → 0

craft("K43_放行0分活动基线差异判例", paid_amount=900.0, order_ts=T(11, 5, 10))
# 奶粉900：>3×258=774(日常阈值) 但 <3×402=1206(活动阈值) → F1不触发 → 0

craft("K44_放行0分注册恰7天", profile=dict(register_days=7),
      paid_amount=520.0, order_ts=T(11, 4, 10))
# reg=7 → F3不触发(<7) → 0

craft("K45_放行0分退款率恰20", profile=dict(refund_rate_pct=20.0, refunds_90d=4),
      paid_amount=85.0, order_ts=T(11, 5, 10))
# rr=20.0 不>20 → F7不触发 → 0

craft("K46_放行0分高风险国金额恰150", paid_amount=150.00, order_ts=T(11, 4, 10),
      shipping_country="KE", billing_country="KE")
# KE & 150 不>150 → F8不触发 → 0

craft("K47_放行10分深夜恰3笔", profile=dict(night_orders_24h=3),
      paid_amount=90.0, order_ts=T(11, 1, 0, 10))
# F9触发(no24恰3≥3, hour0) =10

craft("K48_放行0分直播引流恰2单", profile=dict(live_orders_24h=2),
      channel="抖音直播间", order_type="直播引流", paid_amount=210.0, order_ts=T(11, 7, 15))
# live24=2<3 → F12不触发 → 0

craft("K49_放行0分定金恰3倍基线", order_type="预售定金", merchant="M-1004",
      paid_amount=27.00, goods_amount=180.00, order_ts=T(11, 3, 10))
# 辅食定金27=3×9恰值 → F11不触发(严格>) → 0

craft("K50_放行0分新客常规口径差异判例", profile=dict(register_days=6),
      paid_amount=350.0, order_ts=T(11, 5, 10))
# reg6<7但paid350<500 → F3不触发(活动口径)；常规口径300会触发 → 差异判例

craft("K51_放行15分高风险国阈值命中", paid_amount=160.0, order_ts=T(11, 10, 10),
      shipping_country="RO", billing_country="RO")
# RO & 160>150 → F8=15，峰值日阈值不放松判例

# ============ 特征计算 ============
for t in TXNS:
    t["features"] = features_of(t)
    t["score"] = score_of(t["features"])
    t["action"] = action_of(t["features"], t["score"])
    t["rf"] = []
    if t["features"]["F5"] or t["features"]["F7"]:
        t["rf"].append("RF-11")
    if t["features"]["F11"]:
        t["rf"].append("RF-12")

TXNS.sort(key=lambda x: x["txn_id"])
N = len(TXNS)
tot_amt = round(sum(t["paid_amount"] for t in TXNS), 2)
by_action = {}
for t in TXNS:
    by_action.setdefault(t["action"], []).append(t)
act_stat = {a: (len(v), round(sum(t["paid_amount"] for t in v), 2)) for a, v in by_action.items()}
feat_stat = {}
for code, name, _, _ in FEATURES:
    hit = [t for t in TXNS if t["features"][code]]
    feat_stat[code] = dict(name=name, n=len(hit), amt=round(sum(t["paid_amount"] for t in hit), 2),
                           buyers=len({t["buyer_id"] for t in hit}))
list_n = len([t for t in TXNS if t["features"]["F5"]])
queue_n = len([t for t in TXNS if t["action"] in ("自动拦截", "人工审核")])
uniq_queue_buyers = len({t["buyer_id"] for t in TXNS if t["action"] in ("自动拦截", "人工审核")})
rf11_n = len([t for t in TXNS if "RF-11" in t["rf"]])
rf12_n = len([t for t in TXNS if "RF-12" in t["rf"]])
craft_tags = [t["craft_tag"] for t in TXNS if t["craft_tag"]]

# ============ xlsx 输出助手 ============
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# ============ 附件01 双11大促交易流水明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易流水"
hdr = ["txn_id", "order_no", "buyer_id", "channel", "merchant_code", "merchant_name",
       "category", "order_type", "goods_amount", "paid_amount", "item_qty", "pay_method",
       "card_bin", "device_id", "ip_address", "ip_country", "shipping_country",
       "billing_country", "order_ts", "hour", "ip_distinct_buyers_24h"]
rows = [[t["txn_id"], t["order_no"], t["buyer_id"], t["channel"], t["merchant"], t["merchant_name"],
         t["category"], t["order_type"], t["goods_amount"], t["paid_amount"], t["item_qty"],
         t["pay_method"], t["card_bin"], t["device_id"], t["ip_address"], t["ip_country"],
         t["shipping_country"], t["billing_country"], t["order_ts"].strftime("%Y-%m-%d %H:%M"),
         t["hour"], t["ip_distinct_buyers_24h"]] for t in TXNS]
write_sheet(ws, f"{BRAND} · 双11大促专项 · 附件01 交易流水明细（2025-11-01~11-11，{N}笔）",
            hdr, rows, [13, 12, 10, 11, 12, 16, 9, 10, 11, 11, 8, 9, 11, 12, 14, 9, 9, 9, 15, 6, 12],
            notes=[f"口径：{BRAND}全渠道双11大促期成交交易{N}笔，金额人民币元（实付口径）；"
                   "收货国/账单国为ISO-2码；预售定金与预售尾款为两笔独立支付记录；"
                   "order_type=直播引流即下单渠道为抖音/快手直播间；名单命中、特征与评分须按附件03规则"
                   "由本表+附件02买家画像+附件04名单自行计算，名单版本按订单时间匹配。"])
wb.save(os.path.join(ATT, "附件01_双11大促交易流水明细.xlsx"))

# ============ 附件02 买家画像与历史行为库 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "买家画像"
hdr2 = ["buyer_id", "register_days", "lifetime_orders", "orders_90d", "orders_24h",
        "night_orders_24h", "live_orders_24h", "prior_chargebacks", "refunds_90d", "refund_rate_pct"]
rows2 = [[b["buyer_id"], b["register_days"], b["lifetime_orders"], b["orders_90d"], b["orders_24h"],
          b["night_orders_24h"], b["live_orders_24h"], b["prior_chargebacks"], b["refunds_90d"],
          b["refund_rate_pct"]] for b in sorted(BUYERS.values(), key=lambda x: x["buyer_id"])]
write_sheet(ws, f"{BRAND} · 双11大促专项 · 附件02 买家画像与历史行为库（{len(BUYERS)}个买家）",
            hdr2, rows2, [10, 12, 14, 10, 10, 16, 16, 15, 11, 15],
            notes=["口径：register_days=注册至统计基准日2025-11-12的自然日数；"
                   "orders_24h/night_orders_24h/live_orders_24h=2025-11-11全天（基准日前24h）下单数/"
                   "其中0:00~6:59下单数/其中抖音·快手直播间下单数；"
                   "prior_chargebacks=近90天历史拒付笔数；refund_rate_pct=近90天（2025-08-14~11-11）"
                   "退款订单占该买家同期订单总数的百分比；画像为基准日快照口径，适用于窗口内该买家全部交易判定。"])
wb.save(os.path.join(ATT, "附件02_买家画像与历史行为库.xlsx"))

# ============ 附件03 双11专项风险特征与评分规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "专项规则"
hdr3 = ["规则编号", "规则名称", "规则内容"]
rules = [
    ["RF-01", "数据范围与窗口", "全部渠道2025-11-01~11-11双11大促期交易；统计基准日2025-11-12；金额为人民币元实付口径；交易窗口与名单版本、基线口径见附件04/05"],
    ["RF-02", "金额判定口径", "F1/F3/F8/F11一律按订单实付金额paid_amount判定：预售定金按定金实付、预售尾款按尾款实付；商品总价goods_amount仅作背景不参与金额类特征判定"],
    ["RF-03", "F1活动基线口径", "F1=实付金额>3×类目大促活动基线中位数（基线值见附件05 ACT列：纸尿裤396/奶粉1206/辅食264/洗护354/玩具576/出行装备2115）；大促期金额分布右移，禁止使用日常基线判定F1"],
    ["RF-04", "F2峰值日阈值分段", "常规大促日（11-01~11-09）orders_24h≥5触发；峰值日（11-10~11-11）临时调整为≥8触发；阈值按交易日期分档，同一买家不同日期判定可不同"],
    ["RF-05", "F3新客大额活动口径", "register_days<7 且 实付金额>¥500（大促专项临时口径；常规口径>¥300见附件05 DIFF-03，不得混用）"],
    ["RF-06", "F5名单版本匹配", "名单命中按订单时间戳匹配当时生效版本：V1(10-25起)/V2(11-06起)/V3(11-10起)；名单只增不减，早期版本条目在后续版本期继续有效；匹配规则=IP全等/设备全等/卡BIN前6位前缀"],
    ["RF-07", "F8高风险国口径", "收货国∈高风险名单（附件04静态名单）且实付金额>¥150；峰值期金额阈值不放松"],
    ["RF-08", "评分与封顶", "risk_score=Σ命中特征权重，封顶100分；权重见下表F1~F12"],
    ["RF-09", "强制规则优先", "RF-11：F5名单命中 或 F7历史拒付/高退款 任一命中→最低人工审核（即使评分<40）；RF-12：F11预售定金异常命中→最低人工审核；两条强制规则优先级高于评分分级，峰值期不得豁免"],
    ["RF-10", "边界开闭区间", "判定边界按公式原文：F1/F11/F3/F8金额类均为严格>；F2/F9/F10/F12频次类均为≥；F7退款率为>20%（恰20%不触发）且拒付≥1；F3注册为<7天（恰7天不触发）"],
]
write_sheet(ws, f"{BRAND} · 双11大促专项 · 附件03 双11专项风险特征与评分规则（2025-11-12版）",
            hdr3, rules, [10, 22, 110],
            notes=["说明：①特征明细与权重见下方「特征权重表」sheet；②名单版本与名单条目见附件04；③金额基线、临时调整与不得放松清单见附件05；④峰值日=2025-11-10~11-11。"])

ws2 = wb.create_sheet("特征权重表")
hdr3b = ["feature_code", "特征名称", "计算公式/判定条件", "权重分", "说明"]
rows3b = [[c, n, f, w, "命中即计入风险评分"] for c, n, f, w in FEATURES]
rows3b += [
    ["RF-11", "强制人工审核", "F5名单命中 或 F7历史拒付/高退款 任一命中→最低人工审核（即使评分<40）", "—", "优先级高于评分分级；峰值期不得豁免"],
    ["RF-12", "强制人工审核(大促新增)", "F11预售定金异常命中→最低人工审核（即使评分<40）", "—", "预售定金欺诈敞口大；峰值期不得豁免"],
    ["LV-01", "自动拦截", "风险评分≥70", "—", "拦截并冻结履约，通知买家/商家"],
    ["LV-02", "人工审核", "40≤评分<70，或RF-11/RF-12触发", "—", "转人工审核队列，峰值期4小时内处置"],
    ["LV-03", "放行", "评分<40且RF-11/RF-12均未触发", "—", "正常履约"],
]
write_sheet(ws2, "交易风险特征权重与分级规则（F1~F12/权重/LV-01~03/RF-11/RF-12）",
            hdr3b, rows3b, [12, 18, 60, 8, 32],
            notes=[f"口径：风险评分=Σ命中特征权重，封顶{SCORE_CAP}分；权重合计{sum(W_.values())}；"
                   "判定边界开闭区间按RF-10公式原文；类目金额基线与口径差异见附件05。"])
wb.save(os.path.join(ATT, "附件03_双11专项风险特征与评分规则.xlsx"))

# ============ 附件04 峰值名单更新机制与名单库 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "名单版本机制"
hdr4 = ["版本", "生效起始", "生效区间", "名单规则", "IP黑名单新增", "设备黑名单新增", "BIN可疑段新增"]
rows4 = [
    ["V1", "2025-10-25 00:00", "2025-10-25~11-05", "基线名单，覆盖全窗口", "4个", "3个", "2个"],
    ["V2", "2025-11-06 00:00", "2025-11-06~11-09", "峰值前扩充，只增不减", "新增2个", "新增2个", "新增2个"],
    ["V3", "2025-11-10 00:00", "2025-11-10~11-11(峰值)", "峰值名单，只增不减", "新增3个", "新增3个", "新增2个"],
]
write_sheet(ws, f"{BRAND} · 双11大促专项 · 附件04 峰值名单更新机制（V1/V2/V3）",
            hdr4, rows4, [8, 20, 24, 22, 12, 14, 14],
            notes=["口径：①名单只增不减——V2/V3生效后V1全部条目继续有效；②订单按其时间戳匹配当时生效版本，"
                   "即11-05下单不命中11-06才入库的条目、11-09下单不命中11-10才入库的条目；"
                   "③匹配规则=IP全等/设备ID全等/卡BIN前6位前缀；④高风险收货国名单为静态名单不随版本更新。"])

ws2 = wb.create_sheet("IP黑名单")
rows_ip = [[ip, ver, VERSION_START[ver].strftime("%Y-%m-%d"), CTRY_NAME.get("GLOBAL", "风控运营")] for ip, ver in sorted(IP_LIST.items())]
write_sheet(ws2, "IP黑名单（含首次生效版本）", ["ip_address", "首次生效版本", "生效起始日", "来源"], rows_ip,
            [16, 14, 12, 12],
            notes=["口径：值在生效起始日00:00起命中并持续有效（只增不减）；订单时间戳早于生效日的交易不判命中。"])
ws3 = wb.create_sheet("设备黑名单")
rows_dv = [[d, ver, VERSION_START[ver].strftime("%Y-%m-%d"), "设备指纹引擎"] for d, ver in sorted(DEV_LIST.items())]
write_sheet(ws3, "设备黑名单（含首次生效版本）", ["device_id", "首次生效版本", "生效起始日", "来源"], rows_dv,
            [14, 14, 12, 14],
            notes=["口径：同IP黑名单版本机制。"])
ws4 = wb.create_sheet("卡BIN可疑段")
rows_bn = [[p, ver, VERSION_START[ver].strftime("%Y-%m-%d"), "多品牌BIN库", "前6位前缀匹配"] for p, ver in sorted(BIN_LIST.items())]
write_sheet(ws4, "卡BIN可疑段（含首次生效版本）", ["bin_prefix", "首次生效版本", "生效起始日", "来源", "匹配方式"], rows_bn,
            [12, 14, 12, 12, 14],
            notes=["口径：按卡号前6位前缀匹配；版本机制同上。"])
ws5 = wb.create_sheet("高风险收货国")
rows_ct = [[c, CTRY_NAME[c], "静态名单", "近90天欺诈率高于基线3倍"] for c in HIGH_RISK_CTRY]
write_sheet(ws5, "高风险收货国家/地区名单（F8判定依据，静态不随峰值更新）",
            ["iso2", "country", "名单类型", "note"], rows_ct, [8, 16, 12, 30],
            notes=["口径：F8=收货国∈本名单 且 实付金额>¥150；峰值期金额阈值不放松。"])
wb.save(os.path.join(ATT, "附件04_峰值名单更新机制与名单库.xlsx"))

# ============ 附件05 金额基线与常规口径差异规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目金额基线"
hdr5 = ["category", "日常基线中位数(元)", "大促活动基线中位数(元)", "F1阈值=3×活动基线(元)",
        "日常口径对照阈值=3×日常(元)", "定金基线中位数(元)", "F11阈值=3×定金基线(元)"]
rows5 = [[c, CATS[c]["daily"], CATS[c]["act"], f1_thr(c), CATS[c]["daily"] * 3, CATS[c]["dep"], f11_thr(c)]
         for c in CAT_LIST]
write_sheet(ws, f"{BRAND} · 双11大促专项 · 附件05 类目金额基线（大促活动口径 vs 日常口径）",
            hdr5, rows5, [10, 16, 18, 18, 20, 16, 20],
            notes=["口径：①日常基线中位数=2025-09~10平日类目实付金额中位数；②大促活动基线中位数=双11活动期类目实付金额分布中位数"
                   "（大促期金额分布右移，F1判定必须使用本列而非日常基线）；③定金基线中位数=2024双11预售定金分布中位数；"
                   "④F1/F11判定均按订单实付金额，预售定金按定金实付、尾款按尾款实付。"])

ws2 = wb.create_sheet("口径差异规则")
hdr5b = ["规则编号", "类型", "规则内容"]
diff_rules = [
    ["ADJ-01", "临时调整", "F1金额偏离：大促期改用「3×类目大促活动基线中位数」判定（本表ACT列），替代常规口径「3×日常基线中位数」；金额分布右移下若用日常基线将系统性误报"],
    ["ADJ-02", "临时调整", "F2高频下单：峰值日（2025-11-10~11-11）买家下单频次天然升高，阈值由常规≥5临时调整为≥8；常规大促日（11-01~11-09）仍按≥5"],
    ["ADJ-03", "临时调整", "F3新客大额：活动期客单右移，金额阈值由常规>¥300临时调整为>¥500；注册<7天条件不变"],
    ["ADJ-04", "峰值机制新增", "F5名单判定：峰值期启用名单版本机制（附件04 V1/V2/V3），按订单时间匹�当时生效版本；峰值名单只增不减"],
    ["NF-01", "专项新增", "F11预售定金异常：预售定金单定金实付>3×类目定金基线中位数；命中后按RF-12最低人工审核"],
    ["NF-02", "专项新增", "F12直播引流高频：抖音/快手直播间渠道订单且买家近24h直播引流单≥3；直播间引流是大促新增欺诈入口"],
    ["KEEP-01", "不得放松", "F5名单命中与RF-11强制人工：峰值期不得豁免、不得提高评分门槛；名单命中交易无论评分多低均最低人工审核"],
    ["KEEP-02", "不得放松", "F7历史拒付/高退款与RF-11：峰值期阈值不变（拒付≥1或退款率>20%），不得放松"],
    ["KEEP-03", "不得放松", "F8高风险收货国金额阈值>¥150：峰值期不调整，恰150不触发"],
    ["KEEP-04", "不得放松", "F4收货地不一致、F6预付卡、F9深夜批量、F10同IP多买家：阈值与权重均不调整"],
    ["KEEP-05", "不得放松", "评分规则：Σ权重封顶100、LV分级阈值≥70/≥40、RF-11/RF-12强制规则优先级：峰值期全部不变"],
]
write_sheet(ws2, f"{BRAND} · 双11大促专项 · 附件05 常规口径与大促专项口径差异规则",
            hdr5b, diff_rules, [10, 14, 110],
            notes=["说明：ADJ=临时调整阈值（须在报告中逐项说明调整理由）；KEEP=不得放松项（峰值期风控红线）；"
                   "差异判例交易见交付物「口径差异判例」sheet。"])

ws3 = wb.create_sheet("差异判例说明")
hdr5c = ["判例类型", "常规口径", "大促专项口径", "判例含义"]
case_rules = [
    ["金额偏离基线", "3×日常基线中位数", "3×大促活动基线中位数", "活动期金额右移，日常阈值会把正常大促订单误判为金额偏离；须用活动基线"],
    ["频次阈值", "orders_24h≥5", "峰值日≥8/常规日≥5", "峰值日买家集中下单属正常现象，阈值临时上调；但≥8仍触发，不是豁免"],
    ["新客大额阈值", "实付>¥300", "实付>¥500", "大促客单整体上移，新客大额门槛同步上调；注册<7天条件不变"],
    ["名单生效", "静态名单", "V1/V2/V3按订单时间匹配", "峰值期名单滚动更新，生效前下单不命中新条目；名单只增不减"],
    ["高风险国金额", ">¥150", ">¥150（不变）", "高风险收货敞口不因大促放大而放松"],
    ["强制规则", "RF-11", "RF-11+RF-12", "名单/历史拒付/定金异常均最低人工，峰值期不得豁免"],
]
write_sheet(ws3, "常规口径 vs 大促专项口径 差异判例对照",
            hdr5c, case_rules, [14, 18, 24, 60],
            notes=["说明：本表用于判例说明与报告口径差异章节；具体交易级判例见交付物「口径差异判例」sheet。"])
wb.save(os.path.join(ATT, "附件05_金额基线与常规口径差异规则.xlsx"))

# ============ stats.json ============
stats = {
    "tid": TID, "n_txns": N, "n_buyers": len(BUYERS), "tot_paid": tot_amt,
    "window": ["2025-11-01", "2025-11-11"], "baseline_day": "2025-11-12",
    "peak_dates": ["2025-11-10", "2025-11-11"],
    "act_stat": {a: {"n": v[0], "amt": v[1]} for a, v in act_stat.items()},
    "feat_stat": {c: {"n": s["n"], "amt": s["amt"], "buyers": s["buyers"]}
                  for c, s in feat_stat.items()},
    "list_hit_n": list_n, "queue_n": queue_n, "uniq_queue_buyers": uniq_queue_buyers,
    "rf11_n": rf11_n, "rf12_n": rf12_n,
    "score_dist": {str(s): sum(1 for t in TXNS if t["score"] == s)
                   for s in sorted({t["score"] for t in TXNS})},
    "f5_via": sorted({t["f5_via"] for t in TXNS if t["features"]["F5"]}),
    "craft_tags": craft_tags,
    "baselines": {c: {"daily": CATS[c]["daily"], "act": CATS[c]["act"], "dep": CATS[c]["dep"],
                      "f1_thr": f1_thr(c), "f11_thr": f11_thr(c)} for c in CAT_LIST},
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ============ 交付物：双11大促专项交易风险特征提取报告 ============
wb = openpyxl.Workbook()

# Sheet1 风险特征明细
ws = wb.active
ws.title = "风险特征明细"
hdrD = ["txn_id", "order_no", "buyer_id", "channel", "category", "order_type",
        "paid_amount", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12",
        "risk_score", "处置动作", "强制规则", "命中特征"]
FC = ["F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12"]
rowsD = []
for t in sorted(TXNS, key=lambda x: (x["action"] != "自动拦截", x["action"] != "人工审核", -x["score"])):
    f = t["features"]
    hits = "+".join(k for k in FC if f[k]) or "无"
    rowsD.append([t["txn_id"], t["order_no"], t["buyer_id"], t["channel"], t["category"], t["order_type"],
                  t["paid_amount"]] + ["是" if f[k] else "否" for k in FC] +
                 [t["score"], t["action"], "+".join(t["rf"]) or "—", hits])
write_sheet(ws, f"{BRAND} · 双11大促专项交易风险特征提取明细（2025-11-01~11-11，{N}笔）",
            hdrD, rowsD, [13, 12, 9, 11, 9, 10, 10] + [5] * 12 + [9, 9, 10, 16],
            notes=[f"口径：特征按附件03 F1~F12由附件01流水+附件02买家画像+附件04名单计算；"
                   "评分=Σ权重封顶100，≥70自动拦截/40-69人工/<40放行；RF-11(F5|F7)/RF-12(F11)命中最低人工审核。"])

# Sheet2 特征命中统计
ws = wb.create_sheet("特征命中统计")
hdrS = ["feature_code", "特征名称", "命中笔数", "命中交易金额(元)", "涉及买家数",
        "命中率(占全部交易)", "金额占比(占全部交易金额)"]
rowsS = []
for code, name, _, _ in FEATURES:
    st = feat_stat[code]
    rowsS.append([code, name, st["n"], st["amt"], st["buyers"],
                  f"{st['n']/N*100:.1f}%（分母=全部{N}笔交易）",
                  f"{st['amt']/tot_amt*100:.1f}%（分母=全部交易金额¥{tot_amt:,.2f}）"])
write_sheet(ws, "特征命中统计（命中率/金额占比分母均为全部交易）",
            hdrS, rowsS, [12, 20, 9, 14, 10, 24, 32],
            notes=["口径：命中率=命中笔数/全部交易笔数；金额占比=命中交易实付金额/全部交易实付金额；涉及买家数=去重buyer_id。"])

# Sheet3 分级处置汇总
ws = wb.create_sheet("分级处置汇总")
hdrA = ["处置动作", "交易笔数", "交易金额(元)", "占全部交易笔数", "占全部交易金额", "处置规则"]
rule_map = {"自动拦截": "LV-01 评分≥70", "人工审核": "LV-02 40≤评分<70或RF-11/RF-12", "放行": "LV-03 评分<40且RF未触发"}
rowsA = []
for a in ["自动拦截", "人工审核", "放行"]:
    if a in act_stat:
        rowsA.append([a, act_stat[a][0], act_stat[a][1],
                      f"{act_stat[a][0]/N*100:.1f}%（分母={N}笔）",
                      f"{act_stat[a][1]/tot_amt*100:.1f}%（分母=¥{tot_amt:,.2f}）",
                      rule_map[a]])
write_sheet(ws, "风险分级处置汇总（2025-11-01~11-11）",
            hdrA, rowsA, [10, 9, 14, 20, 28, 34],
            notes=[f"名单命中(F5)交易{list_n}笔；RF-11触发{rf11_n}笔、RF-12触发{rf12_n}笔；"
                   f"进入人工/拦截队列交易{queue_n}笔、涉及去重买家{uniq_queue_buyers}个；峰值期队列响应时限4小时。"])

# Sheet4 名单版本命中明细
ws = wb.create_sheet("名单版本命中明细")
hdrL = ["txn_id", "order_ts", "命中路径", "名单类型", "名单值", "首次生效版本", "是否峰值日订单"]
rowsL = []
for t in sorted(TXNS, key=lambda x: x["order_ts"]):
    if not t["features"]["F5"]:
        continue
    ts = t["order_ts"]
    # 重建命中路径
    via = []
    if t["ip_address"] in IP_LIST and ver_active(IP_LIST[t["ip_address"]], ts):
        via.append(("IP黑名单", t["ip_address"], IP_LIST[t["ip_address"]]))
    if t["device_id"] in DEV_LIST and ver_active(DEV_LIST[t["device_id"]], ts):
        via.append(("设备黑名单", t["device_id"], DEV_LIST[t["device_id"]]))
    b6 = t["card_bin"][:6]
    if b6 in BIN_LIST and ver_active(BIN_LIST[b6], ts):
        via.append(("BIN可疑段", b6, BIN_LIST[b6]))
    for lt, lv, ver in via:
        rowsL.append([t["txn_id"], ts.strftime("%Y-%m-%d %H:%M"), lt, lv, ver,
                      VERSION_START[ver].strftime("%Y-%m-%d"), "是" if ts >= PEAK0 else "否"])
write_sheet(ws, "名单命中交易×生效版本明细（订单按时间戳匹配当时生效名单版本）",
            hdrL, rowsL, [13, 15, 10, 16, 10, 12, 12],
            notes=[f"口径：共{list_n}笔交易命中名单；版本V1=10-25起/V2=11-06起/V3=11-10起，只增不减；"
                   "生效前下单不命中（见K24/K26判例）。"])

# Sheet5 口径差异判例
ws = wb.create_sheet("口径差异判例")
hdrC = ["判例编号", "判例类型", "交易/买家", "关键数值", "常规口径判定", "大促专项判定", "结论"]
case_rows = [
    ["CASE-01", "F1基线口径", "TXN见明细(奶粉¥900)", "900>3×258=774(日常) 但 <3×402=1206(活动)",
     "F1触发(金额偏离)", "F1不触发", "大促期必须用活动基线，否则正常大促订单被误判"],
    ["CASE-02", "F2峰值日阈值", "B-C40两笔(11-05/11-11)", "orders_24h=5", "两日均F2触发(≥5)",
     "11-05触发(≥5)；11-11不触发(需≥8)", "峰值日阈值临时上调，非豁免"],
    ["CASE-03", "F2峰值日仍触发", "买家orders_24h=8@11-11", "8≥8", "触发", "触发", "上调后阈值仍拦截真高频"],
    ["CASE-04", "F3新客大额阈值", "买家reg6天,实付¥350", "350>300(常规) 但 <500(活动)",
     "F3触发", "F3不触发", "新客大额门槛随客单右移上调"],
    ["CASE-05", "名单版本时点", "V2名单IP两笔(11-05/11-07)", "IP=203.0.113.201, V2生效11-06",
     "静态名单两日均命中", "11-05不命中；11-07命中", "名单按订单时间匹配生效版本"],
    ["CASE-06", "名单只增不减", "V1名单IP@11-10(峰值日)", "IP=192.0.2.156, V3生效期",
     "命中", "命中", "早期名单在峰值期继续有效"],
    ["CASE-07", "F8不得放松", "高风险国订单@11-10", "实付¥160>¥150",
     "F8触发", "F8触发", "高风险国金额阈值峰值期不变"],
    ["CASE-08", "RF-11不得豁免", "V3名单IP@11-11 score30", "评分<40但名单命中",
     "RF-11人工", "RF-11人工", "强制规则优先级高于评分，峰值期不得豁免"],
    ["CASE-09", "RF-12定金强制", "预售定金异常 score10", "F11命中",
     "无此规则", "RF-12最低人工", "大促专项新增强制规则"],
]
write_sheet(ws, "常规口径 vs 大促专项口径 差异判例（交易级实例见附件01/02/04）",
            hdrC, case_rows, [10, 14, 22, 34, 16, 22, 40],
            notes=["说明：判例交易编号可在「风险特征明细」按买家/金额/日期定位；本表汇总口径差异结论。"])

wb.save(os.path.join(DEL, "棉朵BloomBaby双11大促专项交易风险特征提取报告.xlsx"))

print("FILES WRITTEN")
for f in sorted(os.listdir(ATT)):
    print(" att:", f)
print(" del:", os.listdir(DEL))
print(" craft:", len(craft_tags), "tags")
