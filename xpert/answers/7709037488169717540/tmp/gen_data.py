#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488169717540 客户分层与画像工作流 > 整合客户行为数据（P1，meta_hit=true）
场景：棉朵BloomBaby 双11大促期行为数据整合。常规四源（交易订单/站内浏览/客服会话/门店POS）
之外新增直播互动行为（UTC时间戳）与预售定金/尾款行为；峰值数据量、发生时间vs接收时间的
实时性口径、大促口径（定金膨胀/尾款合并订单归属/超期未付）、刷量与黄牛剔除判例。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import random
import sys
from collections import defaultdict
from datetime import datetime, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037488169717540"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

RNG = random.Random(20251111)

# 一、口径常量
W0 = datetime(2025, 10, 20, 0, 0, 0)
W1 = datetime(2025, 11, 15, 23, 59, 59)
BAL_DEADLINE = datetime(2025, 11, 3, 23, 59, 59)  # 尾款支付截止（平台规则）

STAGES = [
    ("S1", "预售定金期", "2025-10-20", "2025-10-31"),
    ("S2", "尾款&开门红", "2025-11-01", "2025-11-03"),
    ("S3", "品类轮动期", "2025-11-04", "2025-11-10"),
    ("S4", "狂欢日", "2025-11-11", "2025-11-11"),
    ("S5", "返场期", "2025-11-12", "2025-11-15"),
]


def stage_of(dt):
    d = dt.strftime("%Y-%m-%d")
    for s, _, a, b in STAGES:
        if a <= d <= b:
            return s
    return None


def in_window(dt):
    return W0 <= dt <= W1


def fmt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def fday(dt):
    return dt.strftime("%Y-%m-%d")


def rand_dt(d0, d1, h_lo=8, h_hi=23):
    days = (datetime.fromisoformat(d1) - datetime.fromisoformat(d0)).days
    base = datetime.fromisoformat(d0) + timedelta(days=RNG.randint(0, days))
    return base.replace(hour=RNG.randint(h_lo, h_hi), minute=RNG.randint(0, 59), second=RNG.randint(0, 59))


def stage_dt(weights, h_lo=8, h_hi=23):
    s = RNG.choices(range(len(STAGES)), weights=weights)[0]
    return rand_dt(STAGES[s][2], STAGES[s][3], h_lo, h_hi)


def money(x):
    return round(x, 2)


def norm_phone(p):
    d = "".join(ch for ch in str(p) if ch.isdigit())
    if len(d) == 13 and d.startswith("86"):
        d = d[2:]
    return d


def norm_mail(m):
    return str(m).strip().lower()


# 二、SKU 与客户主数据（附件05 ID映射表的生成源）
SKU_DEFS = [
    ("纸尿裤", "NB-S", 99), ("纸尿裤", "NB-M", 109), ("纸尿裤", "NB-L", 119), ("纸尿裤", "NB-XL", 129),
    ("奶粉", "MLK-1", 268), ("奶粉", "MLK-2", 248), ("奶粉", "MLK-3", 228), ("奶粉", "MLK-4", 208),
    ("辅食", "FOD-M", 39), ("辅食", "FOD-G", 45), ("辅食", "FOD-B", 52), ("辅食", "FOD-S", 36),
    ("洗护", "WASH-B", 69), ("洗护", "WASH-S", 79), ("洗护", "WASH-D", 59), ("洗护", "WASH-C", 89),
    ("玩具", "TOY-P", 119), ("玩具", "TOY-M", 99), ("玩具", "TOY-E", 149), ("玩具", "TOY-R", 89),
    ("出行装备", "TRIP-C", 399), ("出行装备", "TRIP-S", 459), ("出行装备", "TRIP-B", 329), ("出行装备", "TRIP-T", 299),
]
CATS = ["纸尿裤", "奶粉", "辅食", "洗护", "玩具", "出行装备"]
sku2cat = {s: c for c, s, _ in SKU_DEFS}
sku2price = {s: p for _, s, p in SKU_DEFS}
SKU_ALL = [s for _, s, _ in SKU_DEFS]
PRESALE_SKU = [s for _, s, p in SKU_DEFS if p >= 109]  # 预售SKU保底价≥109，定金30膨胀2倍后尾款为正
KEYWORDS = ["纸尿裤NB码", "一段奶粉", "宝宝辅食", "婴儿洗护", "安全座椅", "益智玩具", "纸尿裤大促"]

LIFE = ["孕期", "新生儿期", "婴幼期", "学龄前"]
CITY = ["杭州", "上海", "成都", "深圳", "北京", "广州", "南京", "武汉", "苏州", "长沙"]
CUST = []
for i in range(1, 121):
    CUST.append({
        "cu": f"CU-{i:03d}", "member": f"MB-{1000 + i}",
        "phone": f"139{10000000 + i * 53:08d}",
        "email": f"cu{i:03d}@bloommb.cn",
        "device": f"DEV-{i:03d}", "dy": f"DY-{i:04d}",
        "store": f"ST-{i:04d}", "op": f"OP-{i:04d}",
        "life": LIFE[(i - 1) % 4], "city": CITY[(i - 1) % 10],
    })
# 冲突标识：同一标识值指向2名客户（大促期间家庭共用设备/账号/副卡）
CUST[20]["device"] = CUST[21]["device"] = "DEV-CF11"   # CU-021/CU-022 家庭共用平板
CUST[84]["device"] = CUST[85]["device"] = "DEV-CF12"   # CU-085/CU-086 家庭共用平板
CUST[32]["dy"] = CUST[33]["dy"] = "DY-CF01"            # CU-033/CU-034 夫妻共用抖音账号
CUST[49]["store"] = CUST[50]["store"] = "ST-CF01"      # CU-050/CU-051 门店家庭副卡
# 标识缺口（部分客户无该渠道标识）
for idx, k in [(7, "dy"), (19, "store"), (56, "op"), (73, "device"), (104, "dy"), (111, "store")]:
    CUST[idx - 1][k] = ""
CU2C = {c["cu"]: c for c in CUST}
member2cu = {c["member"]: c["cu"] for c in CUST}
phone2cu = {c["phone"]: c["cu"] for c in CUST}
email2cu = {c["email"]: c["cu"] for c in CUST}
op2cu = {c["op"]: c["cu"] for c in CUST if c["op"]}


def multi_map(key):
    d = defaultdict(list)
    for c in CUST:
        if c[key]:
            d[c[key]].append(c["cu"])
    return d


device2cu = multi_map("device")
dy2cu = multi_map("dy")
store2cu = multi_map("store")

# 测试/已知异常标识（Q4清单，PD-07④剔除）
TEST_MEMBER = {"TEST-001", "TEST-002"}
TEST_PHONE = {"13000000001", "13000000002"}
TEST_DEV = {"DEV-TEST-99"}
TEST_DY = {"TEST-DY-01"}
ANON_DEV = [f"DEV-G0{i}" for i in range(1, 7)]     # 未登录访客设备，映射表无记录
ANON_DY = [f"DY-ANON-0{i}" for i in range(1, 6)]   # 未绑定直播账号

CHAN = ["天猫", "京东", "抖音商城", "私域小程序"]
BTYPE_W = [("商品浏览", 45), ("搜索", 20), ("加购", 25), ("收藏", 10)]
STYPE = ["售前咨询", "售后咨询", "物流查询", "投诉建议"]
PTYPE_W = [("门店购买", 40), ("试用体验", 25), ("亲子活动签到", 20), ("卡券核销", 15)]
STORES = ["上海静安店", "杭州湖滨店", "成都太古里店", "深圳海岸城店", "北京朝阳店"]
LTYPE_W = [("直播间观看", 35), ("点赞", 30), ("评论", 12), ("商品点击", 18), ("关注主播", 5)]
ROOMS = ["棉朵官方直播间", "奶粉喂养专场", "纸尿裤囤货专场", "玩具亲子专场"]
LIVE_DAYS = ["2025-10-25", "2025-10-31", "2025-11-01", "2025-11-03", "2025-11-08",
             "2025-11-10", "2025-11-11", "2025-11-13", "2025-11-15"]
LIVE_W = [6, 8, 10, 10, 8, 10, 30, 9, 9]


def pick_weighted(pairs):
    return RNG.choices([p[0] for p in pairs], weights=[p[1] for p in pairs])[0]


# 三、生成交易订单流水（附件01 sheet1）。行为时间=支付时间（PD-02）。
orders = []


def make_order(cu, paid):
    c = CU2C[cu]
    sku = RNG.choice(SKU_ALL)
    qty = RNG.choices([1, 2, 3], weights=[70, 22, 8])[0]
    use_phone = RNG.random() < 0.85 or not c["op"]
    return {
        "oid": None, "chan": RNG.choice(CHAN),
        "ordered": paid - timedelta(minutes=RNG.randint(1, 45)), "paid": paid,
        "phone": c["phone"] if use_phone else "", "op": "" if use_phone else c["op"],
        "sku": sku, "qty": qty, "amount": money(sku2price[sku] * qty), "note": "",
    }


for c in CUST:
    for _ in range(RNG.choices(range(0, 6), weights=[18, 30, 24, 15, 9, 4])[0]):
        orders.append(make_order(c["cu"], stage_dt([10, 28, 18, 30, 14])))
while len(orders) < 340:  # 大促峰值补量到目标规模
    c = RNG.choice(CUST)
    orders.append(make_order(c["cu"], stage_dt([10, 28, 18, 30, 14])))
# 边界判例：下单在窗口外、支付在窗口内 → 有效（以支付时间归属）
orders.append(make_order("CU-005", datetime(2025, 10, 20, 0, 4, 12)))
orders[-1]["ordered"] = datetime(2025, 10, 19, 23, 58, 40)
# 窗口外剔除：支付在窗口外
orders.append(make_order("CU-012", datetime(2025, 10, 19, 22, 30, 0)))
orders.append(make_order("CU-031", datetime(2025, 11, 16, 0, 9, 5)))
orders[-1]["ordered"] = datetime(2025, 11, 15, 23, 57, 50)
# 测试标识剔除（Q4测试手机号）
for p in TEST_PHONE:
    o = make_order("CU-040", stage_dt([0, 0, 0, 100, 0], 20, 22))
    o["phone"], o["op"] = p, ""
    orders.append(o)
# 黄牛刷单剔除：同一支付手机号10分钟内同SKU订单≥3笔（PD-07③）
c77 = CU2C["CU-077"]
for t in [datetime(2025, 11, 11, 20, 1, 30), datetime(2025, 11, 11, 20, 5, 20), datetime(2025, 11, 11, 20, 8, 45)]:
    o = make_order("CU-077", t)
    o["sku"], o["qty"], o["amount"] = "NB-M", 1, 109.00
    o["phone"], o["op"] = c77["phone"], ""
    orders.append(o)
# 代购未识别：收货手机号非会员且无openID
for p in ["13711112222", "13733334444", "13755556666"]:
    o = make_order("CU-060", stage_dt([0, 30, 0, 30, 40]))
    o["phone"], o["op"] = p, ""
    orders.append(o)
# 先赋订单号，再做ERP重传复制（同订单号两行→PD-06去重）
orders.sort(key=lambda r: (r["paid"], r["chan"]))
for i, o in enumerate(orders, 1):
    o["oid"] = f"SO-{i:05d}"
dup_src = RNG.sample([o for o in orders[:340] if o["phone"] and o["phone"] in phone2cu], 3)
for o in dup_src:
    orders.append(dict(o))
orders.sort(key=lambda r: (r["paid"], r["chan"]))

# 四、生成站内浏览行为（附件01 sheet2）。行为时间=发生时间，接收时间仅审计（PD-02）。
browse = []


def make_browse(cu, dt, member_filled=None, dev=None):
    c = CU2C[cu]
    t = pick_weighted(BTYPE_W)
    obj = RNG.choice(KEYWORDS) if t == "搜索" else RNG.choice(SKU_ALL)
    mf = (RNG.random() < 0.90) if member_filled is None else member_filled
    member = c["member"] if mf else ""
    d = c["device"] if dev is None else dev
    if not d:
        member = c["member"]
    return {"dev": d, "member": member, "btype": t, "obj": obj,
            "happen": dt, "recv": dt + timedelta(seconds=RNG.randint(0, 90))}


for c in CUST:
    mf = True if c["device"] in ("DEV-CF11", "DEV-CF12") else None  # 共享设备客户登录态浏览保底≥1条可匹配
    for _ in range(RNG.choices(range(1, 13), weights=[4, 8, 12, 14, 14, 13, 11, 9, 6, 4, 3, 2])[0]):
        browse.append(make_browse(c["cu"], stage_dt([18, 22, 20, 28, 12]), member_filled=mf))
# 未登录访客（匿名设备，无映射）45条
for _ in range(45):
    dt = stage_dt([18, 22, 20, 28, 12])
    t = pick_weighted(BTYPE_W)
    obj = RNG.choice(KEYWORDS) if t == "搜索" else RNG.choice(SKU_ALL)
    browse.append({"dev": RNG.choice(ANON_DEV), "member": "", "btype": t, "obj": obj,
                   "happen": dt, "recv": dt + timedelta(seconds=RNG.randint(0, 90))})
# 共享设备冲突：member为空时只能按设备匹配，指向2名客户 → 冲突
for _ in range(8):
    browse.append(make_browse("CU-021", stage_dt([10, 25, 25, 30, 10]), member_filled=False, dev="DEV-CF11"))
for _ in range(5):
    browse.append(make_browse("CU-085", stage_dt([10, 25, 25, 30, 10]), member_filled=False, dev="DEV-CF12"))
# 测试设备剔除 2条
for _ in range(2):
    e = make_browse("CU-090", stage_dt([0, 50, 0, 50, 0], 20, 22), member_filled=False, dev="DEV-TEST-99")
    browse.append(e)
# 异常刷量剔除：DEV-BOT1 同设备同SKU同类型 11-11 单日22条（PD-07② >20整组剔除）
for k in range(22):
    dt = datetime(2025, 11, 11, 19 + k // 8, (k * 7) % 60, (k * 13) % 60)
    browse.append({"dev": "DEV-BOT1", "member": "", "btype": "商品浏览", "obj": "NB-S",
                   "happen": dt, "recv": dt + timedelta(seconds=8)})
# 窗口外剔除：发生时间在窗口外
browse.append(make_browse("CU-008", datetime(2025, 10, 19, 21, 10, 0)))
browse.append(make_browse("CU-044", datetime(2025, 11, 16, 9, 5, 0)))
# 延迟重报反向判例：接收时间在窗口内、发生时间在窗口外 → 仍剔除（以发生时间为准）
e = make_browse("CU-066", datetime(2025, 10, 19, 23, 55, 20))
e["recv"] = datetime(2025, 10, 20, 0, 40, 0)
browse.append(e)
# 延迟重报正向判例：发生时间在窗口内、接收时间迟至11-17 → 有效（以发生时间为准）
for cu, hh in [("CU-010", 22), ("CU-030", 23)]:
    e = make_browse(cu, datetime(2025, 11, 15, hh, 58, 40))
    e["recv"] = datetime(2025, 11, 17, 10, 20, 0)
    browse.append(e)
# 去重：同标识/同类型/同SKU/同自然日的重报（保留发生时间最早者）
dup_pool = [b for b in browse if b["member"] and b["btype"] != "搜索" and b["happen"].hour < 12]
for src in RNG.sample(dup_pool, 4):
    e = dict(src)
    e["happen"] = src["happen"].replace(hour=src["happen"].hour + RNG.randint(3, 8))
    e["recv"] = e["happen"] + timedelta(seconds=30)
    browse.append(e)
browse.sort(key=lambda r: r["happen"])
for i, b in enumerate(browse, 1):
    b["eid"] = f"BEV-{i:05d}"

# 五、生成客服会话与门店POS（附件02 两个sheet）
service = []


def make_service(cu, dt, contact_kind=None, raw=None):
    c = CU2C[cu]
    kind = contact_kind or RNG.choices(["邮箱", "手机号"], weights=[62, 38])[0]
    if raw is None:
        raw = c["email"] if kind == "邮箱" else c["phone"]
    return {"sid": None, "kind": kind, "raw": raw,
            "stype": RNG.choice(STYPE), "dt": dt,
            "sku": RNG.choice(SKU_ALL) if RNG.random() < 0.55 else "-"}


svc_days = [15, 25, 22, 25, 13]
for _ in range(94):
    c = RNG.choice(CUST)
    service.append(make_service(c["cu"], stage_dt(svc_days, 9, 22)))
# 大写变体邮箱 5条（PD-10转小写后匹配）
for c in RNG.sample(CUST, 5):
    service.append(make_service(c["cu"], stage_dt(svc_days, 9, 22), contact_kind="邮箱", raw=c["email"].upper()))
# 带分隔符手机号 6条（PD-10数字归一后匹配）
for c in RNG.sample(CUST, 6):
    p = c["phone"]
    raw = f"{p[:3]}-{p[3:7]}-{p[7:]}" if RNG.random() < 0.6 else f"{p[:3]} {p[3:7]} {p[7:]}"
    service.append(make_service(c["cu"], stage_dt(svc_days, 9, 22), contact_kind="手机号", raw=raw))
# 未识别联系方式 4条
for raw, kind in [("guest01@mail.com", "邮箱"), ("guest02@mail.com", "邮箱"),
                  ("13588889999", "手机号"), ("13577778888", "手机号")]:
    service.append(make_service(CUST[0]["cu"], stage_dt(svc_days, 9, 22), contact_kind=kind, raw=raw))
# 窗口外 1条
service.append(make_service("CU-017", datetime(2025, 11, 16, 9, 20, 0)))
# 会话重报去重 1条（仅取映射内邮箱，避免复制未识别行）
src = RNG.choice([s for s in service if s["kind"] == "邮箱" and norm_mail(s["raw"]) in email2cu and s["dt"].hour < 12])
e = dict(src)
e["dt"] = src["dt"].replace(hour=src["dt"].hour + 5)
service.append(e)
service.sort(key=lambda r: r["dt"])
for i, s in enumerate(service, 1):
    s["sid"] = f"SVC-{i:04d}"

pos = []


def make_pos(cu, dt, kind=None, val=None):
    c = CU2C[cu]
    t = pick_weighted(PTYPE_W)
    k = kind or (RNG.choices(["门店会员码", "手机号"], weights=[82, 18])[0])
    v = val or (c["store"] if k == "门店会员码" else c["phone"])
    if not v:
        k, v = "手机号", c["phone"]  # 无门店会员码的客户按手机号标识
    return {"pid": None, "store": RNG.choice(STORES), "kind": k, "val": v, "ptype": t,
            "sku": RNG.choice(SKU_ALL) if t == "门店购买" else "-",
            "amount": money(sku2price[RNG.choice(SKU_ALL)] * RNG.choices([1, 2], [80, 20])[0]) if t == "门店购买" else 0,
            "dt": dt}


for _ in range(136):
    pos.append(make_pos(RNG.choice(CUST)["cu"], stage_dt([12, 20, 20, 30, 18], 10, 21)))
# 手机号含国家码/空格，PD-10归一后匹配 3条
for c in RNG.sample(CUST, 3):
    pos.append(make_pos(c["cu"], stage_dt([12, 20, 20, 30, 18], 10, 21), kind="手机号", val="+86 " + c["phone"]))
# 门店家庭副卡冲突 6条
for _ in range(6):
    pos.append(make_pos("CU-050", stage_dt([10, 20, 20, 35, 15], 10, 21), kind="门店会员码", val="ST-CF01"))
# 散客手机号未识别 5条
for p in ["13666661111", "13666662222", "13666663333", "13666664444", "13666665555"]:
    pos.append(make_pos("CU-098", stage_dt([12, 20, 20, 30, 18], 10, 21), kind="手机号", val=p))
# 窗口外 1条
pos.append(make_pos("CU-023", datetime(2025, 10, 19, 15, 30, 0)))
# 重报去重 1条（仅取可唯一匹配的行）
src = RNG.choice([r for r in pos if r["ptype"] != "门店购买" and r["dt"].hour < 14
                  and ((r["kind"] == "门店会员码" and len(store2cu.get(r["val"], [])) == 1)
                       or (r["kind"] == "手机号" and norm_phone(r["val"]) in phone2cu))])
e = dict(src)
e["dt"] = src["dt"].replace(hour=src["dt"].hour + 4)
pos.append(e)
pos.sort(key=lambda r: r["dt"])
for i, r in enumerate(pos, 1):
    r["pid"] = f"POS-{i:04d}"

# 六、生成直播互动行为日志（附件03，UTC+0时间戳，PD-02 +8换算）
live = []


def make_live(uid, bj_dt, ltype=None, room=None):
    t = ltype or pick_weighted(LTYPE_W)
    return {"uid": uid, "room": room or RNG.choice(ROOMS), "ltype": t,
            "sku": RNG.choice(SKU_ALL) if t == "商品点击" else "-",
            "utc": bj_dt - timedelta(hours=8)}


live_pool = [c for c in CUST if c["dy"] and c["dy"] != "DY-CF01"]
for _ in range(585):
    c = RNG.choice(live_pool)
    day = RNG.choices(LIVE_DAYS, weights=LIVE_W)[0]
    bj = rand_dt(day, day, 19, 23)
    live.append(make_live(c["dy"], bj))
# 共享抖音账号冲突 12条
for _ in range(12):
    day = RNG.choices(LIVE_DAYS, weights=LIVE_W)[0]
    live.append(make_live("DY-CF01", rand_dt(day, day, 19, 23)))
# 匿名直播观众 48条
for _ in range(48):
    day = RNG.choices(LIVE_DAYS, weights=LIVE_W)[0]
    live.append(make_live(RNG.choice(ANON_DY), rand_dt(day, day, 19, 23)))
# 测试账号 2条
for _ in range(2):
    live.append(make_live("TEST-DY-01", rand_dt("2025-11-10", "2025-11-10", 20, 22)))
# 机器刷量：DY-BOT-77 同一分钟内点赞60次（PD-07① >50/min 整组剔除）
for k in range(60):
    live.append(make_live("DY-BOT-77", datetime(2025, 11, 11, 20, 0, 0) + timedelta(seconds=k), ltype="点赞", room="棉朵官方直播间"))
# UTC边界判例：UTC 11-15 17:20 → 北京11-16 01:20 越界剔除
live.append(make_live("DY-0002", datetime(2025, 11, 16, 1, 20, 0)))
# UTC边界判例：UTC 10-19 16:40 → 北京10-20 00:40 进入窗口（有效）
live.append(make_live("DY-0005", datetime(2025, 10, 20, 0, 40, 0)))
# 去重：同UID/同类型/同SKU/同北京自然日重报（复制到同一北京日内更晚时刻）
dup_pool = [v for v in live if v["ltype"] == "商品点击" and v["uid"] in dy2cu
            and len(dy2cu[v["uid"]]) == 1 and v["utc"].hour <= 13]
for src in RNG.sample(dup_pool, 3):
    e = dict(src)
    e["utc"] = src["utc"] + timedelta(hours=1, minutes=RNG.randint(0, 50))
    live.append(e)
live.sort(key=lambda r: r["utc"])
for i, v in enumerate(live, 1):
    v["eid"] = f"LEV-{i:05d}"

# 七、生成预售定金与尾款行为（附件04 两个sheet，PD-08合并/PD-09膨胀口径）
deposits, finals = [], []
pre_buyers = RNG.sample([c for c in CUST], 109 - 2)  # 107名会员 + 2个未映射会员
presale_orders = []
for c in pre_buyers:
    sku = RNG.choice(PRESALE_SKU)
    presale_orders.append({"member": c["member"], "phone": c["phone"], "sku": sku,
                           "price": sku2price[sku], "dep": 30, "mult": 2,
                           "dt": rand_dt("2025-10-20", "2025-10-31", 9, 23)})
# 未映射会员2单（未识别）
for m, ph in [("MB-8801", "13111110001"), ("MB-8802", "13111110002")]:
    sku = RNG.choice(PRESALE_SKU)
    presale_orders.append({"member": m, "phone": ph, "sku": sku,
                           "price": sku2price[sku], "dep": 30, "mult": 2,
                           "dt": rand_dt("2025-10-20", "2025-10-31", 9, 23)})
presale_orders.sort(key=lambda r: r["dt"])
for i, p in enumerate(presale_orders, 1):
    p["pid"] = f"PRE-{i:05d}"
# 窗口外定金（10-19）与测试账号定金
c_out = CU2C["CU-014"]
deposits.append({"pid": "PRE-0000A", "member": c_out["member"], "phone": c_out["phone"],
                 "sku": "MLK-2", "price": 248, "dep": 30, "mult": 2, "dt": datetime(2025, 10, 19, 22, 10, 0)})
deposits.append({"pid": "PRE-0000B", "member": "TEST-002", "phone": "13000000002",
                 "sku": "NB-L", "price": 119, "dep": 30, "mult": 2, "dt": datetime(2025, 10, 25, 14, 20, 0)})
deposits.extend(presale_orders)
# 定金重复上报 1条（同预售单号留最早）
src = RNG.choice(presale_orders)
deposits.append(dict(src, dt=src["dt"] + timedelta(hours=2)))
deposits.sort(key=lambda r: r["dt"])
for i, d in enumerate(deposits, 1):
    d["did"] = f"DEP-{i:04d}"
# 尾款：94单按期支付（11-01~11-03），1单超期支付（11-05，超时关单已退款→剔除），14单未付
paid_orders = RNG.sample([p for p in presale_orders if p["member"] in member2cu], 95)
for k, p in enumerate(paid_orders):
    late = (k == 0)  # 第1单超期
    bal = p["price"] - p["dep"] * p["mult"]
    finals.append({"bid": f"BAL-{k + 1:04d}", "pid": p["pid"], "member": p["member"],
                   "due": money(bal), "paid_amt": money(bal),
                   "dt": rand_dt("2025-11-05", "2025-11-05", 10, 20) if late else rand_dt("2025-11-01", "2025-11-03", 8, 23),
                   "status": "超时关单已退款" if late else "正常支付"})
finals.sort(key=lambda r: r["dt"])
# 验证预售结构
valid_orders = [p for p in presale_orders]  # 109个唯一预售单
paid_set = {f["pid"] for f in finals if f["status"] == "正常支付"}
late_set = {f["pid"] for f in finals if f["status"] != "正常支付"}
assert len(valid_orders) == 109 and len(paid_set) == 94 and len(late_set) == 1
assert late_set.isdisjoint(paid_set)


# 八、清洗引擎：剔除 → 去重 →（预售合并）→ 匹配。匹配率分母=有效事件。
def cattle_scalper(rows):
    """PD-07③ 同一支付手机号10分钟内同SKU订单≥3笔 → 整组剔除。"""
    bad = set()
    by = defaultdict(list)
    for i, o in enumerate(rows):
        if o["phone"]:
            by[(o["phone"], o["sku"])].append((i, o["paid"]))
    for _, lst in by.items():
        lst.sort(key=lambda x: x[1])
        for a in range(len(lst)):
            grp = [lst[a][0]]
            for b in range(a + 1, len(lst)):
                if (lst[b][1] - lst[a][1]) <= timedelta(minutes=10):
                    grp.append(lst[b][0])
            if len(grp) >= 3:
                bad.update(grp)
    return bad


def day_group(rows, keyfn):
    by = defaultdict(list)
    for i, r in enumerate(rows):
        by[keyfn(r)].append(i)
    out = set()
    for _, lst in by.items():
        if len(lst) > 20:
            out.update(lst)
    return out


def min_group(rows, keyfn, limit=50):
    by = defaultdict(list)
    for i, r in enumerate(rows):
        by[keyfn(r)].append(i)
    out = set()
    for _, lst in by.items():
        if len(lst) > limit:
            out.update(lst)
    return out


def funnel():
    F = {}
    # 交易订单
    bad = cattle_scalper(orders)
    stat = {"raw": len(orders), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    surv = []
    for i, o in enumerate(orders):
        if not in_window(o["paid"]):
            stat["excl"]["窗口外(支付时间)"] += 1; o["disp"] = ("excl", "窗口外")
        elif o["phone"] in TEST_PHONE:
            stat["excl"]["测试标识"] += 1; o["disp"] = ("excl", "测试")
        elif i in bad:
            stat["excl"]["黄牛刷单"] += 1; o["disp"] = ("excl", "黄牛")
        else:
            surv.append(o)
    seen = set()
    for o in surv:
        if o["oid"] in seen:
            stat["dup"] += 1; o["disp"] = ("dup",)
        else:
            seen.add(o["oid"])
            stat["valid"] += 1
            if o["phone"] and o["phone"] in phone2cu:
                o["disp"] = ("matched", phone2cu[o["phone"]]); stat["matched"] += 1
            elif o["op"] and o["op"] in op2cu:
                o["disp"] = ("matched", op2cu[o["op"]]); stat["matched"] += 1
            else:
                k = o["phone"] or o["op"] or o["oid"]
                o["disp"] = ("unid", k); stat["unid"][k] += 1
    F["交易订单流水"] = stat
    # 站内浏览
    bad = day_group(browse, lambda r: (r["dev"], r["btype"], r["obj"], fday(r["happen"])))
    stat = {"raw": len(browse), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    surv = []
    for i, b in enumerate(browse):
        if not in_window(b["happen"]):
            stat["excl"]["窗口外(发生时间)"] += 1; b["disp"] = ("excl", "窗口外")
        elif b["dev"] in TEST_DEV:
            stat["excl"]["测试标识"] += 1; b["disp"] = ("excl", "测试")
        elif i in bad:
            stat["excl"]["异常刷量"] += 1; b["disp"] = ("excl", "刷量")
        else:
            surv.append(b)
    seen = set()
    for b in surv:
        key = (b["member"] or b["dev"], b["btype"], b["obj"], fday(b["happen"]))
        if key in seen:
            stat["dup"] += 1; b["disp"] = ("dup",)
        else:
            seen.add(key)
            stat["valid"] += 1
            if b["member"] and b["member"] in member2cu:
                b["disp"] = ("matched", member2cu[b["member"]]); stat["matched"] += 1
            else:
                lst = device2cu.get(b["dev"], [])
                if len(lst) == 1:
                    b["disp"] = ("matched", lst[0]); stat["matched"] += 1
                elif len(lst) > 1:
                    b["disp"] = ("conflict", b["dev"]); stat["conflict"][b["dev"]] += 1
                else:
                    b["disp"] = ("unid", b["dev"]); stat["unid"][b["dev"]] += 1
    F["站内浏览行为"] = stat
    # 客服会话
    stat = {"raw": len(service), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    surv = []
    for s in service:
        if not in_window(s["dt"]):
            stat["excl"]["窗口外"] += 1; s["disp"] = ("excl", "窗口外")
        else:
            surv.append(s)
    seen = set()
    for s in surv:
        key = ((norm_mail(s["raw"]) if s["kind"] == "邮箱" else norm_phone(s["raw"])), s["stype"], fday(s["dt"]))
        if key in seen:
            stat["dup"] += 1; s["disp"] = ("dup",)
        else:
            seen.add(key)
            stat["valid"] += 1
            if s["kind"] == "邮箱":
                cu = email2cu.get(norm_mail(s["raw"]))
            else:
                cu = phone2cu.get(norm_phone(s["raw"]))
            if cu:
                s["disp"] = ("matched", cu); stat["matched"] += 1
            else:
                s["disp"] = ("unid", s["raw"]); stat["unid"][s["raw"]] += 1
    F["客服会话记录"] = stat
    # 门店POS
    stat = {"raw": len(pos), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    surv = []
    for r in pos:
        if not in_window(r["dt"]):
            stat["excl"]["窗口外"] += 1; r["disp"] = ("excl", "窗口外")
        else:
            surv.append(r)
    seen = set()
    for r in surv:
        key = (r["val"], r["ptype"], r["sku"], fday(r["dt"]))
        if key in seen:
            stat["dup"] += 1; r["disp"] = ("dup",)
        else:
            seen.add(key)
            stat["valid"] += 1
            if r["kind"] == "门店会员码":
                lst = store2cu.get(r["val"], [])
                if len(lst) == 1:
                    r["disp"] = ("matched", lst[0]); stat["matched"] += 1
                elif len(lst) > 1:
                    r["disp"] = ("conflict", r["val"]); stat["conflict"][r["val"]] += 1
                else:
                    r["disp"] = ("unid", r["val"]); stat["unid"][r["val"]] += 1
            else:
                cu = phone2cu.get(norm_phone(r["val"]))
                if cu:
                    r["disp"] = ("matched", cu); stat["matched"] += 1
                else:
                    r["disp"] = ("unid", r["val"]); stat["unid"][r["val"]] += 1
    F["门店POS行为"] = stat
    # 直播互动
    bad = min_group(live, lambda r: (r["uid"], r["ltype"], r["utc"].strftime("%Y-%m-%d %H:%M")))
    stat = {"raw": len(live), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    surv = []
    for i, v in enumerate(live):
        bj = v["utc"] + timedelta(hours=8)
        v["bj"] = bj
        if not in_window(bj):
            stat["excl"]["窗口外(UTC+8换算)"] += 1; v["disp"] = ("excl", "窗口外")
        elif v["uid"] in TEST_DY:
            stat["excl"]["测试标识"] += 1; v["disp"] = ("excl", "测试")
        elif i in bad:
            stat["excl"]["机器刷量"] += 1; v["disp"] = ("excl", "刷量")
        else:
            surv.append(v)
    seen = set()
    for v in surv:
        key = (v["uid"], v["ltype"], v["sku"], fday(v["bj"]))
        if key in seen:
            stat["dup"] += 1; v["disp"] = ("dup",)
        else:
            seen.add(key)
            stat["valid"] += 1
            lst = dy2cu.get(v["uid"], [])
            if len(lst) == 1:
                v["disp"] = ("matched", lst[0]); stat["matched"] += 1
            elif len(lst) > 1:
                v["disp"] = ("conflict", v["uid"]); stat["conflict"][v["uid"]] += 1
            else:
                v["disp"] = ("unid", v["uid"]); stat["unid"][v["uid"]] += 1
    F["直播互动行为"] = stat
    # 预售定金+尾款（行级剔除/去重后按预售单号合并：1成交=1行为事件）
    stat = {"raw": len(deposits) + len(finals), "excl": defaultdict(int), "dup": 0, "merge": 0,
            "valid": 0, "matched": 0, "conflict": defaultdict(int), "unid": defaultdict(int)}
    dep_ok = {}
    seen = set()
    for d in deposits:
        if not in_window(d["dt"]):
            stat["excl"]["窗口外"] += 1; d["disp"] = ("excl", "窗口外")
        elif d["member"] in TEST_MEMBER:
            stat["excl"]["测试标识"] += 1; d["disp"] = ("excl", "测试")
        elif d["pid"] in seen:
            stat["dup"] += 1; d["disp"] = ("dup",)
        else:
            seen.add(d["pid"])
            dep_ok[d["pid"]] = d
            d["disp"] = None
    fin_ok = {}
    for f in finals:
        if f["status"] != "正常支付" or f["dt"] > BAL_DEADLINE:
            stat["excl"]["超期尾款(关单退款)"] += 1; f["disp"] = ("excl", "超期")
        elif not in_window(f["dt"]):
            stat["excl"]["窗口外"] += 1; f["disp"] = ("excl", "窗口外")
        else:
            fin_ok[f["pid"]] = f
            f["disp"] = None
    for p, d in dep_ok.items():
        if p in fin_ok:
            stat["merge"] += 1
            d["disp"] = ("presale_deal", fin_ok[p])
        else:
            d["disp"] = ("presale_unpaid",)
    stat["valid"] = len(dep_ok)  # 合并后行为事件数 = 预售成交 + 定金未付
    for p, d in dep_ok.items():
        cu = member2cu.get(d["member"])
        if cu:
            stat["matched"] += 1
            d["cu"] = cu
        else:
            stat["unid"][d["member"]] += 1
            d["cu"] = None
    F["预售定金与尾款"] = stat
    return F


F = funnel()
SRC_NAMES = ["交易订单流水", "站内浏览行为", "客服会话记录", "门店POS行为", "直播互动行为", "预售定金与尾款"]

# 九、客户级聚合（画像输出）
AGG = {c["cu"]: defaultdict(int) for c in CUST}
AMT = {c["cu"]: defaultdict(float) for c in CUST}
CAT_CNT = {c["cu"]: defaultdict(int) for c in CUST}
SRC_SET = {c["cu"]: set() for c in CUST}
STG_SET = {c["cu"]: set() for c in CUST}
LAST = {}

def touch(cu, src, dt, cat=None):
    SRC_SET[cu].add(src)
    s = stage_of(dt)
    if s:
        STG_SET[cu].add(s)
    if cat:
        CAT_CNT[cu][cat] += 1
    if cu not in LAST or dt > LAST[cu]:
        LAST[cu] = dt

for o in orders:
    if o["disp"][0] == "matched":
        cu = o["disp"][1]
        AGG[cu]["现货订单"] += 1
        AMT[cu]["现货金额"] += o["amount"]
        touch(cu, "交易订单流水", o["paid"], sku2cat[o["sku"]])
for b in browse:
    if b["disp"][0] == "matched":
        cu = b["disp"][1]
        AGG[cu][b["btype"]] += 1
        touch(cu, "站内浏览行为", b["happen"], sku2cat.get(b["obj"]))
for s in service:
    if s["disp"][0] == "matched":
        cu = s["disp"][1]
        AGG[cu]["客服会话"] += 1
        touch(cu, "客服会话记录", s["dt"], sku2cat.get(s["sku"]))
for r in pos:
    if r["disp"][0] == "matched":
        cu = r["disp"][1]
        AGG[cu][r["ptype"]] += 1
        if r["ptype"] == "门店购买":
            AMT[cu]["门店金额"] += r["amount"]
        touch(cu, "门店POS行为", r["dt"], sku2cat.get(r["sku"]))
for v in live:
    if v["disp"][0] == "matched":
        cu = v["disp"][1]
        AGG[cu]["直播" + v["ltype"]] += 1
        touch(cu, "直播互动行为", v["bj"], sku2cat.get(v["sku"]))
for d in deposits:
    if d.get("disp") and d["disp"][0] in ("presale_deal", "presale_unpaid") and d.get("cu"):
        cu = d["cu"]
        if d["disp"][0] == "presale_deal":
            f = d["disp"][1]
            AGG[cu]["预售成交"] += 1
            AMT[cu]["预售金额"] += money(d["dep"] + f["paid_amt"])
            touch(cu, "预售定金与尾款", f["dt"], sku2cat[d["sku"]])
        else:
            AGG[cu]["定金未付"] += 1
            AMT[cu]["未付定金"] += d["dep"]
            touch(cu, "预售定金与尾款", d["dt"], sku2cat[d["sku"]])

# 全部120名客户窗口内≥1条已匹配行为
assert all(sum(AGG[c["cu"]].values()) >= 1 for c in CUST), [c["cu"] for c in CUST if sum(AGG[c["cu"]].values()) == 0]


def top1(cu):
    cnt = CAT_CNT[cu]
    if not cnt:
        return "—"
    best = max(cnt.values())
    return sorted([k for k, v in cnt.items() if v == best], key=lambda c: CATS.index(c))[0]


def tag(cu):
    a = AGG[cu]
    live_n = a["直播直播间观看"] + a["直播点赞"] + a["直播评论"] + a["直播商品点击"] + a["直播关注主播"]
    if len(SRC_SET[cu]) == 6:
        return "全源活跃"
    if a["预售成交"] >= 1 and live_n >= 8:
        return "预售转化+直播高互动"
    if a["预售成交"] >= 1:
        return "预售转化"
    if live_n >= 10:
        return "直播高互动"
    if a["定金未付"] >= 1:
        return "定金未付待召回"
    return "常规参与"


# 十、写附件
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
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


# 附件01：交易订单流水 + 站内浏览行为
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易订单流水"
rows = [[o["oid"], o["chan"], fmt(o["ordered"]), fmt(o["paid"]), o["phone"], o["op"],
         o["sku"], o["qty"], o["amount"], "现货订单", o["note"]] for o in orders]
write_sheet(ws, f"棉朵BloomBaby双11大促期全渠道交易订单流水（原始{len(orders)}条）",
            ["订单号", "渠道", "下单时间(北京)", "支付时间(北京)", "收货手机号", "平台openID", "SKU", "数量", "实付金额(元)", "订单类型", "备注"],
            rows, [12, 12, 20, 20, 14, 12, 10, 8, 12, 12, 10],
            notes=["行为归属时间=支付时间（PD-02）；订单号ERP重传按PD-06去重；手机号/openID经附件05映射归属客户。"])
ws = wb.create_sheet("站内浏览行为")
rows = [[b["eid"], b["dev"], b["member"], b["btype"], b["obj"], fmt(b["happen"]), fmt(b["recv"])] for b in browse]
write_sheet(ws, f"棉朵BloomBaby双11大促期站内浏览行为日志（原始{len(browse)}条）",
            ["事件ID", "设备ID", "会员ID(未登录为空)", "事件类型", "对象(SKU/搜索词)", "发生时间(北京)", "接收时间(北京)"],
            rows, [12, 12, 16, 12, 14, 20, 20],
            notes=["行为归属时间=发生时间（PD-02），接收时间仅作延迟审计；同标识/类型/SKU/自然日重报按PD-06去重。"])
wb.save(os.path.join(ATT, "附件01_大促交易与站内浏览日志.xlsx"))

# 附件02：客服会话 + 门店POS
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客服会话"
rows = [[s["sid"], s["kind"], s["raw"], s["stype"], fmt(s["dt"]), s["sku"]] for s in service]
write_sheet(ws, f"棉朵BloomBaby双11大促期客服会话记录（原始{len(service)}条）",
            ["会话ID", "联系方式类型", "联系方式原文", "会话类型", "会话时间(北京)", "关联SKU"],
            rows, [12, 14, 26, 14, 20, 10],
            notes=["联系方式含大写邮箱/带分隔符手机号（Q1），按PD-10规范化后匹配。"])
ws = wb.create_sheet("门店POS")
rows = [[r["pid"], r["store"], r["kind"], r["val"], r["ptype"], r["sku"], r["amount"], fmt(r["dt"])] for r in pos]
write_sheet(ws, f"棉朵BloomBaby双11大促期门店POS行为记录（原始{len(pos)}条）",
            ["记录ID", "门店", "标识类型", "标识值", "行为类型", "SKU", "金额(元)", "发生时间(北京)"],
            rows, [12, 14, 12, 16, 16, 10, 10, 20],
            notes=["门店会员码与手机号等价匹配（PD-03/PD-10）；存在门店家庭副卡共享会员码判例。"])
wb.save(os.path.join(ATT, "附件02_客服会话与门店POS记录.xlsx"))

# 附件03：直播互动行为（UTC）
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "直播互动行为"
rows = [[v["eid"], v["uid"], v["room"], v["ltype"], v["sku"], fmt(v["utc"])] for v in live]
write_sheet(ws, f"棉朵BloomBaby双11大促期直播互动行为日志（原始{len(live)}条，UTC+0）",
            ["事件ID", "抖音UID", "直播间", "事件类型", "SKU(仅商品点击)", "时间戳(UTC+0)"],
            rows, [12, 14, 18, 14, 14, 20],
            notes=["抖音开放平台导出为UTC+0时间戳（Q2），须+8小时换算北京时间后再做窗口过滤与去重。"])
wb.save(os.path.join(ATT, "附件03_直播互动行为日志.xlsx"))

# 附件04：预售定金 + 尾款
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "定金支付记录"
rows = [[d["did"], d["pid"], d["member"], d["phone"], d["sku"], d["price"], d["dep"], d["mult"],
         money(d["dep"] * d["mult"]), fmt(d["dt"])] for d in deposits]
write_sheet(ws, f"棉朵BloomBaby双11预售定金支付记录（原始{len(deposits)}条）",
            ["定金流水号", "预售单号", "会员ID", "手机号", "SKU", "商品预售价(元)", "定金实付(元)", "膨胀倍率", "抵扣金额(元)", "定金支付时间(北京)"],
            rows, [12, 12, 12, 14, 10, 12, 12, 10, 12, 20],
            notes=["抵扣金额=定金实付×膨胀倍率（PD-09）；定金期2025-10-20~10-31；同预售单号重复上报按PD-06去重。"])
ws = wb.create_sheet("尾款支付记录")
rows = [[f["bid"], f["pid"], f["member"], f["due"], f["paid_amt"], fmt(f["dt"]), f["status"]] for f in finals]
write_sheet(ws, f"棉朵BloomBaby双11预售尾款支付记录（原始{len(finals)}条）",
            ["尾款流水号", "预售单号", "会员ID", "尾款应付(元)", "实付金额(元)", "支付时间(北京)", "状态"],
            rows, [12, 12, 12, 12, 12, 20, 16],
            notes=[f"尾款截止{fmt(BAL_DEADLINE)}（平台规则）；超时关单退款记录按PD-08剔除，对应定金保留未付口径。"])
wb.save(os.path.join(ATT, "附件04_预售定金与尾款行为.xlsx"))

# 附件05：ID映射 + 规则 + 质量问题 + SKU映射 + 阶段字典
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客户ID映射表"
rows = [[c["cu"], c["member"], c["phone"], c["email"], c["device"], c["dy"], c["store"], c["op"], c["life"], c["city"]] for c in CUST]
write_sheet(ws, "棉朵BloomBaby客户ID映射表（120名会员，唯一权威映射）",
            ["客户ID", "会员ID", "手机号", "邮箱", "站内设备ID", "抖音UID", "门店会员码", "平台openID", "生命周期阶段", "常驻城市"],
            rows, [10, 10, 14, 22, 12, 10, 12, 12, 12, 10],
            notes=["同一标识值指向≥2名客户时按PD-04判冲突；空值=该客户无此渠道标识。"])
ws = wb.create_sheet("大促整合规则")
write_sheet(ws, "双11大促期行为数据整合规则 PD-01~PD-10", ["规则", "内容", "目的"], [
    ["PD-01", "整合窗口=2025-10-20 00:00:00~2025-11-15 23:59:59北京时间（含首尾），覆盖S1预售定金期/S2尾款&开门红/S3品类轮动期/S4狂欢日/S5返场期五阶段；所有源统一换算北京时间后过滤", "统一大促窗口"],
    ["PD-02", "直播互动日志为UTC+0时间戳，+8小时换算北京时间；交易订单以支付时间为行为时间（下单时间不参与归属）；站内浏览以发生时间为准，接收时间仅作延迟审计、不改变窗口归属", "统一时间口径"],
    ["PD-03", "ID匹配优先级：会员ID>平台openID/抖音UID>门店会员码>手机号(规范化)>邮箱(规范化)>设备ID；附件05客户ID映射表为唯一权威映射，跨源取各源可用标识", "统一身份解析"],
    ["PD-04", "同一标识值在映射表指向≥2名客户且无更高优先级标识可判定时，该标识产生的事件判冲突，不归属任何客户，单列冲突清单", "边界归属判定"],
    ["PD-05", "标识在映射表无记录的事件归未识别访客，按匿名标识聚合，不得按昵称/SKU/地域/IP猜测归属", "未识别处理"],
    ["PD-06", "去重：同来源/同标识/同事件类型/同SKU（无SKU则同对象）/同自然日仅保留发生时间最早1条；交易订单按订单号去重（ERP重传）；预售定金按预售单号去重；跨来源不去重", "重报清理"],
    ["PD-07", "刷量与异常剔除：①同一标识1分钟内同类互动>50次判机器刷量整组剔除；②同标识同SKU同类型单自然日>20条判异常刷量整组剔除；③同一支付手机号10分钟内同SKU订单≥3笔判黄牛刷单整组剔除；④Q4测试账号与测试标识整组剔除；⑤行为时间在窗口外剔除", "大促噪声剔除"],
    ["PD-08", "预售尾款合并：同一预售单号的定金支付+尾款支付合并为1个预售成交行为归属客户；尾款截止2025-11-03 23:59:59，超时关单退款的尾款记录剔除，其定金保留为定金未付行为；未付定金不重复计成交", "大促订单归属"],
    ["PD-09", "定金膨胀口径：预售成交金额=定金实付+尾款实付；膨胀抵扣（定金×倍率-定金）为平台让利不计入成交金额、不得重复计入；客户成交金额合计=现货实付+预售成交实付", "金额口径"],
    ["PD-10", "联系方式规范化：邮箱统一转小写；手机号去空格/横线/国家码取11位数字；门店POS手机号与门店会员码等价匹配", "规范化匹配"],
], [8, 110, 20])
ws = wb.create_sheet("数据质量问题")
write_sheet(ws, "已知数据质量问题清单 Q1~Q6", ["编号", "问题描述", "处置规则"], [
    ["Q1", "客服系统导出联系方式含大写邮箱变体与带分隔符/国家码手机号", "PD-10规范化后匹配"],
    ["Q2", "直播互动日志时间戳为UTC+0且存在跨日界记录", "PD-02 +8换算后再做窗口过滤"],
    ["Q3", "站内浏览存在网络延迟重报：部分记录接收时间晚于发生时间最长约36小时，个别记录接收时间在窗口内但发生时间在窗口外", "PD-02以发生时间为准"],
    ["Q4", "已知测试账号与测试标识：会员TEST-001/TEST-002、手机号13000000001/13000000002、设备DEV-TEST-99、抖音TEST-DY-01", "PD-07④整组剔除"],
    ["Q5", "预售尾款存在超时关单退款记录与逾期未付定金", "PD-08超期尾款剔除、定金保留未付口径"],
    ["Q6", "大促期间存在直播间高频点赞刷量、站内同SKU异常浏览、黄牛同手机号分钟级批量下单", "PD-07①②③按阈值整组剔除并单列明细"],
], [8, 88, 40])
ws = wb.create_sheet("SKU一级类目映射")
rows = [[s, sku2cat[s], sku2price[s], "纸尿裤/奶粉/辅食/洗护/玩具/出行装备六级类目之一"] for s in SKU_ALL]
write_sheet(ws, "SKU一级类目映射与大促价", ["SKU", "一级类目", "大促价(元)", "备注"], rows, [12, 12, 12, 40])
ws = wb.create_sheet("大促阶段字典")
write_sheet(ws, "双11大促阶段字典", ["阶段", "阶段名", "开始", "结束", "说明"],
            [[s, n, a, b, "行为阶段归属按行为时间所在自然日判定"] for s, n, a, b in STAGES],
            [8, 14, 12, 12, 44])
wb.save(os.path.join(ATT, "附件05_客户ID映射与大促整合规则.xlsx"))

# 十一、汇总统计
def fnum(stat):
    excl = sum(stat["excl"].values())
    conflict = sum(stat["conflict"].values())
    unid = sum(stat["unid"].values())
    return excl, conflict, unid


TOT = {"raw": 0, "excl": 0, "dup": 0, "merge": 0, "valid": 0, "matched": 0, "conflict": 0, "unid": 0}
for s in SRC_NAMES:
    st = F[s]
    e, cf, u = fnum(st)
    TOT["raw"] += st["raw"]; TOT["excl"] += e; TOT["dup"] += st["dup"]
    TOT["merge"] += st["merge"]; TOT["valid"] += st["valid"]; TOT["matched"] += st["matched"]
    TOT["conflict"] += cf; TOT["unid"] += u
assert TOT["valid"] == TOT["raw"] - TOT["excl"] - TOT["dup"] - TOT["merge"]
assert TOT["valid"] == TOT["matched"] + TOT["conflict"] + TOT["unid"]

presale_deal = F["预售定金与尾款"]["merge"]
presale_unpaid = F["预售定金与尾款"]["valid"] - presale_deal
presale_gmv = sum(d["dep"] + d["disp"][1]["paid_amt"] for d in deposits if d.get("disp") and d["disp"][0] == "presale_deal")
unpaid_dep_amt = sum(d["dep"] for d in deposits if d.get("disp") and d["disp"][0] == "presale_unpaid")
spot_gmv = sum(o["amount"] for o in orders if o["disp"][0] == "matched")
pos_gmv = sum(r["amount"] for r in pos if r["disp"][0] == "matched" and r["ptype"] == "门店购买")
expand_amt = sum(d["dep"] * (d["mult"] - 1) for d in deposits if d.get("disp") and d["disp"][0] == "presale_deal")

src_dist = defaultdict(int)
for c in CUST:
    src_dist[len(SRC_SET[c["cu"]])] += 1
top1_dist = defaultdict(int)
for c in CUST:
    top1_dist[top1(c["cu"])] += 1
tag_dist = defaultdict(int)
for c in CUST:
    tag_dist[tag(c["cu"])] += 1
max_ev_cu = max(CUST, key=lambda c: sum(AGG[c["cu"]].values()))
s4_matched = sum(1 for cu in SRC_SET for _ in [0] if "S4" in STG_SET[cu])
s4_events = 0
for o in orders:
    if o["disp"][0] == "matched" and stage_of(o["paid"]) == "S4":
        s4_events += 1
for b in browse:
    if b["disp"][0] == "matched" and stage_of(b["happen"]) == "S4":
        s4_events += 1
for s in service:
    if s["disp"][0] == "matched" and stage_of(s["dt"]) == "S4":
        s4_events += 1
for r in pos:
    if r["disp"][0] == "matched" and stage_of(r["dt"]) == "S4":
        s4_events += 1
for v in live:
    if v["disp"][0] == "matched" and stage_of(v["bj"]) == "S4":
        s4_events += 1

# 十二、交付物
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
rate = lambda m, v: f"{m}/{v}={m / v * 100:.1f}%"
write_sheet(ws, "棉朵BloomBaby双11大促期客户行为数据整合报告——结论摘要", ["项目", "结果", "口径/依据"], [
    ["整合窗口", f"{fmt(W0)}~{fmt(W1)}北京时间", "PD-01，S1预售定金期~S5返场期"],
    ["原始事件", f"{TOT['raw']}条（六源）", "附件01~04原始行合计"],
    ["剔除", f"{TOT['excl']}条", "PD-07窗口外/测试/刷量+PD-08超期尾款"],
    ["去重", f"{TOT['dup']}条", "PD-06"],
    ["预售尾款合并", f"{presale_deal}对", "PD-08：定金+尾款→1个预售成交行为"],
    ["有效行为事件", f"{TOT['valid']}条", "原始-剔除-去重-合并扣减"],
    ["已匹配", f"{TOT['matched']}条", "PD-03按附件05映射归属"],
    ["冲突", f"{TOT['conflict']}条", "PD-04：4个共享标识"],
    ["未识别", f"{TOT['unid']}条", "PD-05"],
    ["整体匹配率", rate(TOT["matched"], TOT["valid"]), "已匹配÷有效事件"],
    ["客户规模", "120名会员全部有窗口内已匹配行为", "附件05映射表"],
    ["现货成交金额", money(spot_gmv), "已匹配订单实付合计"],
    ["预售成交/未付", f"{presale_deal}单/{presale_unpaid}单", f"尾款付订转化率{presale_deal / (presale_deal + presale_unpaid) * 100:.1f}%"],
    ["预售成交金额", money(presale_gmv), "PD-09：定金实付+尾款实付"],
    ["定金未付金额", money(unpaid_dep_amt), "不计入成交金额（PD-09）"],
    ["膨胀抵扣让利", money(expand_amt), "定金×(倍率-1)，不计入成交金额"],
    ["门店购买金额", money(pos_gmv), "已匹配门店购买合计"],
    ["成交金额合计", money(spot_gmv + presale_gmv), "现货+预售成交（PD-09）"],
    ["S4狂欢日已匹配行为", f"{s4_events}条", "峰值日占比" + rate(s4_events, TOT["matched"])],
], [20, 56, 52])
ws = wb.create_sheet("分源清洗漏斗与匹配统计")
hdr = ["来源", "原始", "剔除", "去重", "合并扣减", "有效", "已匹配", "冲突", "未识别", "匹配率", "剔除构成", "冲突标识", "未识别标识构成"]
rows = []
for s in SRC_NAMES:
    st = F[s]
    e, cf, u = fnum(st)
    rows.append([s, st["raw"], e, st["dup"], st["merge"], st["valid"], st["matched"], cf, u,
                 f"{st['matched'] / st['valid'] * 100:.1f}%",
                 "；".join(f"{k}{v}" for k, v in st["excl"].items()),
                 "；".join(f"{k}×{v}" for k, v in st["conflict"].items()) or "-",
                 "；".join(f"{k}×{v}" for k, v in st["unid"].items()) or "-"])
rows.append(["合计", TOT["raw"], TOT["excl"], TOT["dup"], TOT["merge"], TOT["valid"], TOT["matched"],
             TOT["conflict"], TOT["unid"], f"{TOT['matched'] / TOT['valid'] * 100:.1f}%", "-", "-", "-"])
write_sheet(ws, "六源清洗漏斗与匹配率（分母=有效事件）", hdr, rows,
            [16, 8, 8, 8, 10, 8, 8, 8, 8, 10, 46, 34, 60])
ws = wb.create_sheet("客户行为汇总")
hdr = ["客户ID", "生命周期", "现货订单", "现货金额", "预售成交", "预售成交金额", "定金未付", "未付定金",
       "成交金额合计", "商品浏览", "搜索", "加购", "收藏", "客服会话", "门店购买", "门店其他行为",
       "直播观看", "直播点赞", "直播评论", "商品点击", "关注主播", "行为事件总数", "行为来源数",
       "活跃阶段数", "兴趣类目TOP1", "最近行为时间", "大促标签"]
rows = []
for c in CUST:
    cu = c["cu"]
    a = AGG[cu]
    store_other = a["试用体验"] + a["亲子活动签到"] + a["卡券核销"]
    total_ev = sum(a.values())
    amt = money(AMT[cu]["现货金额"] + AMT[cu]["预售金额"])
    rows.append([cu, c["life"], a["现货订单"], money(AMT[cu]["现货金额"]), a["预售成交"], money(AMT[cu]["预售金额"]),
                 a["定金未付"], money(AMT[cu]["未付定金"]), amt, a["商品浏览"], a["搜索"], a["加购"], a["收藏"],
                 a["客服会话"], a["门店购买"], store_other, a["直播直播间观看"], a["直播点赞"], a["直播评论"],
                 a["直播商品点击"], a["直播关注主播"], total_ev, len(SRC_SET[cu]), len(STG_SET[cu]),
                 top1(cu), fmt(LAST[cu]), tag(cu)])
write_sheet(ws, "客户行为汇总（120名会员，已匹配事件客户级聚合）", hdr, rows,
            [10, 10, 9, 10, 9, 12, 9, 10, 12, 9, 8, 8, 8, 9, 9, 12, 9, 9, 9, 9, 9, 11, 10, 10, 12, 20, 18],
            notes=["成交金额合计=现货实付+预售成交实付（PD-09）；行为事件总数含预售成交/定金未付合并后事件。"])
ws = wb.create_sheet("冲突与未识别聚合")
rows = []
for s in SRC_NAMES:
    st = F[s]
    for k, v in st["conflict"].items():
        cus = device2cu.get(k) or dy2cu.get(k) or store2cu.get(k) or []
        rows.append([s, "冲突", k, v, "、".join(cus), "PD-04：共享标识不归属任何一方"])
    for k, v in st["unid"].items():
        rows.append([s, "未识别", k, v, "-", "PD-05：映射表无记录，按匿名标识聚合"])
write_sheet(ws, "冲突与未识别事件聚合清单", ["来源", "类别", "标识", "事件数", "涉及客户", "处置"],
            rows, [16, 8, 18, 8, 20, 40])
ws = wb.create_sheet("大促专项口径")
write_sheet(ws, "大促专项口径判例（预售合并/膨胀/未付/刷量剔除/时间口径）", ["类别", "对象", "判定", "依据"], [
    ["预售尾款合并", f"{presale_deal}个预售单", "定金+尾款合并为1个预售成交行为", "PD-08"],
    ["定金未付", f"{presale_unpaid}单", f"逾期未付定金保留为定金未付行为，未付定金{money(unpaid_dep_amt)}元不计成交", "PD-08/PD-09"],
    ["超期尾款", "1笔（11-05支付，超时关单已退款）", "剔除；其定金转入未付", "PD-08"],
    ["定金膨胀", f"{presale_deal}单共让利{money(expand_amt)}元", "抵扣为平台让利不计入成交金额", "PD-09"],
    ["机器刷量", "DY-BOT-77一分钟点赞60次", "整组剔除60条", "PD-07①"],
    ["异常刷量", "DEV-BOT1单日同SKU浏览22条", "整组剔除22条", "PD-07②"],
    ["黄牛刷单", "CU-077手机号10分钟同SKU订单3笔", "整组剔除3笔", "PD-07③"],
    ["测试标识", "TEST-001/TEST-002/1300000000x/DEV-TEST-99/TEST-DY-01", "整组剔除", "PD-07④/Q4"],
    ["UTC换算", "UTC 11-15 17:20→北京11-16越界剔除；UTC 10-19 16:40→北京10-20保留", "1剔1留", "PD-02"],
    ["支付时间口径", "下单10-19支付10-20的订单有效；下单11-15支付11-16的订单剔除", "以支付时间归属", "PD-02"],
    ["发生vs接收时间", "接收11-17/发生11-15的浏览有效；接收10-20/发生10-19的浏览剔除", "以发生时间归属", "PD-02"],
    ["狂欢日峰值", f"S4单日已匹配{s4_events}条", "峰值占比为" + f"{s4_events / TOT['matched'] * 100:.1f}%", "PD-01阶段归属"],
], [16, 66, 56, 12])
ws = wb.create_sheet("Q1~Q6处置")
write_sheet(ws, "数据质量问题Q1~Q6处置结果", ["编号", "处置结果", "涉及数量"], [
    ["Q1", "5条大写邮箱+6条带分隔符手机号经PD-10规范化后正常匹配；3条POS手机号含+86/空格经归一匹配", "14条"],
    ["Q2", "直播UTC+8换算后过滤：1条越界剔除（UTC 11-15 17:20→北京11-16），1条跨日界进入窗口保留", "2条判例"],
    ["Q3", "2条发生11-15/接收11-17的延迟记录保留为有效；1条接收10-20/发生10-19的记录剔除", "3条判例"],
    ["Q4", f"测试标识剔除：订单{sum(v for k, v in F['交易订单流水']['excl'].items() if '测试' in k)}笔+浏览{sum(v for k, v in F['站内浏览行为']['excl'].items() if '测试' in k)}条+直播{sum(v for k, v in F['直播互动行为']['excl'].items() if '测试' in k)}条+定金{sum(v for k, v in F['预售定金与尾款']['excl'].items() if '测试' in k)}条", "7条"],
    ["Q5", "1笔超期尾款剔除，对应定金转入定金未付；定金未付共" + str(presale_unpaid) + "单", f"{presale_unpaid}单未付"],
    ["Q6", "刷量/黄牛剔除：直播点赞" + str(F["直播互动行为"]["excl"]["机器刷量"]) + "条+站内浏览" + str(F["站内浏览行为"]["excl"]["异常刷量"]) + "条+黄牛订单" + str(F["交易订单流水"]["excl"]["黄牛刷单"]) + "笔，明细见大促专项口径表", f"{F['直播互动行为']['excl']['机器刷量'] + F['站内浏览行为']['excl']['异常刷量'] + F['交易订单流水']['excl']['黄牛刷单']}条"],
], [8, 92, 14])
ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], [
    ["有效事件", f"原始{TOT['raw']}-剔除{TOT['excl']}-去重{TOT['dup']}-合并{TOT['merge']}", TOT["valid"]],
    ["整体匹配率", f"已匹配{TOT['matched']}÷有效{TOT['valid']}", f"{TOT['matched'] / TOT['valid'] * 100:.1f}%"],
    ["预售合并", "有按期尾款的预售单数=合并扣减=预售成交", presale_deal],
    ["定金未付", f"有效预售单{F['预售定金与尾款']['valid']}-成交{presale_deal}", presale_unpaid],
    ["预售成交金额", "Σ(定金实付30+尾款实付)", money(presale_gmv)],
    ["成交金额合计", f"现货{money(spot_gmv)}+预售{money(presale_gmv)}", money(spot_gmv + presale_gmv)],
    ["冲突", "DEV-CF11+DEV-CF12+DY-CF01+ST-CF01事件数", TOT["conflict"]],
    ["未识别", "匿名设备+匿名UID+散客手机+未映射联系方式+代购+未映射预售会员", TOT["unid"]],
], [20, 76, 16])
wb.save(os.path.join(DEL, "棉朵BloomBaby双11大促期客户行为数据整合报告.xlsx"))

# 十三、stats.json
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby双11大促期行为数据整合：六源+峰值口径+预售合并/膨胀+刷量剔除",
    "window": {"start": fmt(W0), "end": fmt(W1), "tz": "北京时间", "stages": {s: f"{a}~{b}" for s, _, a, b in STAGES}},
    "total": {**TOT, "match_rate": TOT["matched"] / TOT["valid"]},
    "sources": {s: {"raw": F[s]["raw"], "excl": dict(F[s]["excl"]), "excl_total": sum(F[s]["excl"].values()),
                    "dup": F[s]["dup"], "merge": F[s]["merge"], "valid": F[s]["valid"],
                    "matched": F[s]["matched"], "conflict": dict(F[s]["conflict"]),
                    "conflict_total": sum(F[s]["conflict"].values()),
                    "unid": dict(F[s]["unid"]), "unid_total": sum(F[s]["unid"].values()),
                    "match_rate": F[s]["matched"] / F[s]["valid"]} for s in SRC_NAMES},
    "presale": {"orders": F["预售定金与尾款"]["valid"], "deals": presale_deal, "unpaid": presale_unpaid,
                "deal_rate": presale_deal / F["预售定金与尾款"]["valid"], "gmv": money(presale_gmv),
                "unpaid_deposit": money(unpaid_dep_amt), "expand_amt": money(expand_amt)},
    "gmv": {"spot": money(spot_gmv), "presale": money(presale_gmv), "store": money(pos_gmv),
            "deal_total": money(spot_gmv + presale_gmv)},
    "peak": {"s4_matched_events": s4_events, "s4_share": s4_events / TOT["matched"],
             "customers_active_s4": s4_matched},
    "customers": {"count": len(CUST), "source_dist": {k: v for k, v in sorted(src_dist.items())},
                  "top1_dist": dict(top1_dist), "tag_dist": dict(tag_dist),
                  "max_events_cu": {"cu": max_ev_cu["cu"], "events": sum(AGG[max_ev_cu["cu"]].values()),
                                    "sources": len(SRC_SET[max_ev_cu["cu"]])}},
    "conflict_ids": {k: sorted(v) for k, v in {"DEV-CF11": device2cu["DEV-CF11"], "DEV-CF12": device2cu["DEV-CF12"],
                                               "DY-CF01": dy2cu["DY-CF01"], "ST-CF01": store2cu["ST-CF01"]}.items()},
    "edge_cases": {"utc_out": "UTC 2025-11-15 17:20→北京11-16 01:20 剔除",
                   "utc_in": "UTC 2025-10-19 16:40→北京10-20 00:40 保留",
                   "pay_time_in": "下单10-19/支付10-20 有效",
                   "pay_time_out": "下单11-15/支付11-16 剔除",
                   "recv_delay_keep": "发生11-15/接收11-17 ×2 保留",
                   "recv_delay_drop": "发生10-19/接收10-20 ×1 剔除",
                   "late_final": "1笔11-05超期尾款剔除→定金转未付"},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(f"{TID}: raw={TOT['raw']} valid={TOT['valid']} matched={TOT['matched']} "
      f"rate={TOT['matched'] / TOT['valid'] * 100:.1f}% presale={presale_deal}/{F['预售定金与尾款']['valid']} "
      f"conflict={TOT['conflict']} unid={TOT['unid']}")
for s in SRC_NAMES:
    st = F[s]
    print(f"  {s}: raw={st['raw']} excl={sum(st['excl'].values())} dup={st['dup']} merge={st['merge']} "
          f"valid={st['valid']} matched={st['matched']} rate={st['matched'] / st['valid'] * 100:.1f}%")
