#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037371006078756 客户分层与画像工作流 > 整合客户行为数据（P1，meta_hit=true）
场景：棉朵BloomBaby全渠道常规期客户行为数据整合。交易（天猫/京东/抖音/私域）+浏览+客服+门店POS四源，
核心机制为多源ID映射优先级与冲突判定、时间口径换算（UTC/账期/营业日）、去重与剔除、匹配率统计、客户行为画像聚合。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成的明细重算写入 stats.json，不硬编码。
"""
import json
import os
import random
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037371006078756"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
W0 = datetime(2025, 9, 1, 0, 0, 0)
W1 = datetime(2025, 9, 30, 23, 59, 59)
POS_CUTOFF_H = 4
SEED = 20250901

CATEGORIES = ["纸尿裤", "奶粉", "辅食", "洗护", "玩具", "出行装备"]
CAT_WEIGHT = {"纸尿裤": 0.28, "奶粉": 0.24, "辅食": 0.18, "洗护": 0.12, "玩具": 0.10, "出行装备": 0.08}
SKUS = {
    "SK-NB301": "纸尿裤", "SK-NB302": "纸尿裤", "SK-NB303": "纸尿裤", "SK-NB304": "纸尿裤", "SK-NB305": "纸尿裤",
    "SK-MLK301": "奶粉", "SK-MLK302": "奶粉", "SK-MLK303": "奶粉", "SK-MLK304": "奶粉", "SK-MLK305": "奶粉",
    "SK-FD301": "辅食", "SK-FD302": "辅食", "SK-FD303": "辅食", "SK-FD304": "辅食",
    "SK-WH301": "洗护", "SK-WH302": "洗护", "SK-WH303": "洗护",
    "SK-TY301": "玩具", "SK-TY302": "玩具", "SK-TY303": "玩具",
    "SK-TR301": "出行装备", "SK-TR302": "出行装备",
}
CAT_SKUS = defaultdict(list)
for _s, _c in SKUS.items():
    CAT_SKUS[_c].append(_s)
SKU_PRICE = {"纸尿裤": (89, 329), "奶粉": (199, 599), "辅食": (39, 129),
             "洗护": (59, 199), "玩具": (49, 399), "出行装备": (129, 899)}
BROWSE_TYPES = ["浏览", "搜索", "加购", "收藏"]
BROWSE_TYPE_W = [0.50, 0.20, 0.15, 0.15]
STORES = ["棉朵BloomBaby静安店", "棉朵BloomBaby徐汇店", "棉朵BloomBaby杭州湖滨店", "棉朵BloomBaby深圳南山店"]
SVC_TOPICS = ["订单物流查询", "退换货咨询", "纸尿裤尺码咨询", "奶粉段数与喂养咨询", "发票申请",
              "优惠券与满减咨询", "门店导航与营业时间", "跨境订单清关咨询", "产品过敏与成分咨询", "会员权益咨询"]
HERO = "MB-0048"
CONFLICT_DEV = "DEV-CF01"
CONFLICT_DEV_MEMBERS = ["MB-0055", "MB-0056"]
CONFLICT_PHONE = "13900005678"
CONFLICT_PHONE_MEMBERS = ["MB-0021", "MB-0034"]
# 两对冲突会员均不进入订单/POS/浏览额外池的加权抽样（避免共享手机号/设备在弱标识路径产生意外冲突）
SPECIAL_EXCLUDE = set(CONFLICT_DEV_MEMBERS) | set(CONFLICT_PHONE_MEMBERS) | {HERO}
CHANNELS = ["天猫", "京东", "抖音", "私域"]
CHAN_FIELD = {"天猫": "tm", "京东": "jd", "抖音": "dy", "私域": "wx"}
CHAN_PREFIX = {"天猫": "TM", "京东": "JD", "抖音": "DY", "私域": "WX"}


def rand_dt(rng, d0=W0, d1=W1):
    span = (d1 - d0).total_seconds()
    return d0 + timedelta(seconds=rng.randrange(int(span)))


def pick_sku(rng):
    cat = rng.choices(list(CAT_WEIGHT), weights=list(CAT_WEIGHT.values()), k=1)[0]
    return rng.choice(CAT_SKUS[cat]), cat


def price_for(cat, rng):
    lo, hi = SKU_PRICE[cat]
    return rng.randrange(lo, hi + 1, 10)


def write_table(wb, sheet_name, title, headers, rows, widths):
    if len(wb.worksheets) == 1 and wb.active.title == "Sheet" and wb.active.max_row == 1:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for r, row in enumerate(rows, 4):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = "A4"
    return ws


def save_wb(wb, path):
    wb.save(path)


def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def iso_utc(dt_beijing):
    return (dt_beijing - timedelta(hours=8)).strftime("%Y-%m-%dT%H:%M:%SZ")


def parse_utc(s):
    return datetime.strptime(s, "%Y-%m-%dT%H:%M:%SZ") + timedelta(hours=8)


def norm_phone(p):
    d = re.sub(r"\D", "", str(p or ""))
    if len(d) == 13 and d.startswith("86"):
        d = d[2:]
    return d


# ============================================================
# 1. 会员主数据（120名）
# ============================================================
rng = random.Random(SEED)
members = []
_pool = set()
while len(_pool) < 300:
    _pool.add(f"139{rng.randrange(10**8):08d}")
_pool.discard(CONFLICT_PHONE)
_phones = sorted(_pool)[:118]
_life = (["孕期"] * 15 + ["新生儿(0-6月)"] * 30 + ["婴幼(6-36月)"] * 45 + ["学龄前(3-6岁)"] * 30)
_levels = (["普通会员"] * 70 + ["银卡"] * 30 + ["金卡"] * 15 + ["钻石"] * 5)
rng.shuffle(_life)
rng.shuffle(_levels)
_pi = 0
_dev_seq = 0
for i in range(120):
    mno = f"MB-{i+1:04d}"
    if mno in CONFLICT_PHONE_MEMBERS:
        phone = CONFLICT_PHONE
    else:
        phone = _phones[_pi]
        _pi += 1
    m = {"member_no": mno, "phone": phone, "wx": None, "dy": None, "tm": None, "jd": None,
         "device": None, "life": _life[i], "level": _levels[i]}
    m["wx"] = f"wx_{rng.randrange(16**8):016x}"
    if rng.random() < 0.60:
        m["dy"] = f"dy_{rng.randrange(16**8):016x}"
    if rng.random() < 0.70:
        m["tm"] = f"tm_{rng.randrange(16**8):016x}"
    if rng.random() < 0.55:
        m["jd"] = f"jd_{rng.randrange(16**8):016x}"
    if mno in CONFLICT_DEV_MEMBERS:
        m["device"] = CONFLICT_DEV
    elif rng.random() < 0.80:
        _dev_seq += 1
        m["device"] = f"DEV-{_dev_seq:04d}"
    members.append(m)
MEM = {m["member_no"]: m for m in members}
MEMBER_NOS = [m["member_no"] for m in members]
NON_SPECIAL = [m for m in members if m["member_no"] not in CONFLICT_DEV_MEMBERS]
NON_SPECIAL_NOS = [m["member_no"] for m in NON_SPECIAL]
# 进入"已匹配事件"归属的安全池：剔除两对冲突会员与HERO（HERO走保底配额）
SAFE_NOS = [n for n in NON_SPECIAL_NOS if n not in SPECIAL_EXCLUDE]

phone_index = defaultdict(set)
wx_index = {}
dy_index = {}
tm_index = {}
jd_index = {}
device_index = defaultdict(set)
for m in members:
    phone_index[m["phone"]].add(m["member_no"])
    wx_index[m["wx"]] = m["member_no"]
    if m["dy"]:
        dy_index[m["dy"]] = m["member_no"]
    if m["tm"]:
        tm_index[m["tm"]] = m["member_no"]
    if m["jd"]:
        jd_index[m["jd"]] = m["member_no"]
    if m["device"]:
        device_index[m["device"]].add(m["member_no"])

_guest_phones = set()
while len(_guest_phones) < 80:
    p = f"137{rng.randrange(10**8):08d}"
    if p not in phone_index:
        _guest_phones.add(p)
GUEST_PHONES = sorted(_guest_phones)
ANON_DEVICES = [f"DEV-V{i:02d}" for i in range(1, 9)]

_seq = defaultdict(int)


def nid(prefix):
    _seq[prefix] += 1
    return f"{prefix}{_seq[prefix]:05d}"


def wchoice(nos, weights=None, k=1):
    return rng.choices(nos, weights=weights, k=k)[0] if k == 1 else rng.choices(nos, weights=weights, k=k)


def member_weights(nos, boost=None):
    """与 nos 对齐的权重：SPECIAL_EXCLUDE 与 boost 中显式给 0 的成员不参与加权抽样。"""
    boost = boost or {}
    return [0.0 if m in SPECIAL_EXCLUDE else boost.get(m, 1.0) for m in nos]


# ============================================================
# 2. 附件01 交易订单：matched400 + conflict5 + unmatched21 + excluded5 + dup6 = 437
# ============================================================
orders = []


def add_order(channel, pay_dt, cid="", phone="", sku=None, cat=None, flag="正常",
              bill_date="", raw_time=None, tz="北京时间"):
    if sku is None:
        sku, cat = pick_sku(rng)
    else:
        cat = SKUS[sku]
    _seq["O"] += 1
    ono = f"{CHAN_PREFIX[channel]}202509{_seq['O']:05d}"
    orders.append({
        "ono": ono, "channel": channel, "cid": cid, "phone": phone,
        "pay_dt": pay_dt, "bill_date": bill_date,
        "raw_time": raw_time if raw_time is not None else fmt_dt(pay_dt),
        "tz": tz, "sku": sku, "cat": cat, "amount": price_for(cat, rng), "flag": flag,
    })
    return orders[-1]


def emit_order(channel, pay_dt, mno=None, cid="", phone="", **kw):
    """按会员生成一致ID的订单；mno=None 表示游客/冲突（cid/phone 显式给）。"""
    if mno is not None:
        m = MEM[mno]
        f = CHAN_FIELD[channel]
        if cid == "" and m[f] and rng.random() < 0.70:
            cid = m[f]
        if phone == "":
            phone = m["phone"]
            if rng.random() < 0.04:
                phone = "+86 " + phone[:3] + " " + phone[3:]
    if channel == "抖音":
        return add_order(channel, pay_dt, cid=cid, phone=phone,
                         raw_time=iso_utc(pay_dt), tz="UTC", **kw)
    return add_order(channel, pay_dt, cid=cid, phone=phone,
                     bill_date=pay_dt.strftime("%Y-%m-%d") if channel == "京东" else "",
                     raw_time=fmt_dt(pay_dt), tz="北京时间", **kw)


# --- matched 400：397 normal + 2 priority + 1 UTC trap ---
matched_specs = []
# priority 2：渠道标识→A，手机号→B（不同会员）→ 归属A
for _ in range(2):
    c = rng.choice(CHANNELS)
    f = CHAN_FIELD[c]
    candA = [m for m in members if m[f] and m["member_no"] != HERO]
    mA = rng.choice(candA)
    mB = rng.choice([m for m in members if m["member_no"] not in (mA["member_no"], HERO)])
    matched_specs.append({"kind": "prio", "channel": c, "mA": mA, "mB": mB})
# UTC trap 1：抖音 UTC 2025-08-31T16:20 -> 北京 9/1 00:20（入窗口）
_mT = wchoice(SAFE_NOS)
matched_specs.append({"kind": "trap", "channel": "抖音", "member": MEM[_mT]})
# normal 397：HERO 保底10（加权池排除HERO保证确定性）+ 其余加权
_normal_members = [HERO] * 10
for _ in range(387):
    _normal_members.append(wchoice(MEMBER_NOS, member_weights(MEMBER_NOS)))
rng.shuffle(_normal_members)
# channel 配额（397）：大致按渠道体量
_chan_quota = (["天猫"] * 134 + ["京东"] * 110 + ["抖音"] * 85 + ["私域"] * 68)
rng.shuffle(_chan_quota)
for i, mno in enumerate(_normal_members):
    matched_specs.append({"kind": "normal", "channel": _chan_quota[i], "member": MEM[mno]})

matched_order_rows = []
for sp in matched_specs:
    pay = rand_dt(rng)
    if sp["kind"] == "prio":
        mA, mB, c = sp["mA"], sp["mB"], sp["channel"]
        row = emit_order(c, pay, mno=None, cid=mA[CHAN_FIELD[c]], phone=mB["phone"])
    elif sp["kind"] == "trap":
        m = sp["member"]
        cid = m["dy"] if rng.random() < 0.7 else ""
        pay_trap = parse_utc("2025-08-31T16:20:00Z")
        row = add_order("抖音", pay_trap, cid=cid, phone=m["phone"],
                        raw_time="2025-08-31T16:20:00Z", tz="UTC")
    else:
        row = emit_order(sp["channel"], pay, mno=sp["member"]["member_no"])
    matched_order_rows.append(row)

# --- conflict 5：渠道标识空 + 共享手机号 ---
for c, n in [("天猫", 2), ("京东", 2), ("私域", 1)]:
    for _ in range(n):
        emit_order(c, rand_dt(rng), mno=None, cid="", phone=CONFLICT_PHONE)

# --- unmatched 21：游客渠道标识 + 游客手机号 ---
for c, n in [("抖音", 8), ("天猫", 6), ("京东", 4), ("私域", 3)]:
    for k in range(n):
        gp = GUEST_PHONES[(len(orders) + k) % len(GUEST_PHONES)]
        prefix = {"天猫": "tm", "京东": "jd", "抖音": "dy", "私域": "wx"}[c]
        cid = f"{prefix}_guest_{rng.randrange(16**6):06x}" if rng.random() < 0.6 else ""
        emit_order(c, rand_dt(rng), mno=None, cid=cid, phone=gp)

# --- excluded 5 ---
emit_order("天猫", datetime(2025, 9, 15, 10, 0), mno=wchoice(NON_SPECIAL_NOS), flag="测试单")
emit_order("天猫", datetime(2025, 8, 30, 15, 30), mno=wchoice(NON_SPECIAL_NOS))
# 抖音 UTC 越界：UTC 2025-09-30T17:30 -> 北京 10-01 01:30
_mX = wchoice(NON_SPECIAL_NOS)
emit_order("抖音", parse_utc("2025-09-30T17:30:00Z"), mno=_mX)  # tz=UTC, raw_time 会是北京时间！需手动覆盖
orders[-1]["raw_time"] = "2025-09-30T17:30:00Z"
orders[-1]["tz"] = "UTC"
# 京东 账期陷阱：支付 10-01 00:30（越界），账期日 9-30
emit_order("京东", datetime(2025, 10, 1, 0, 30), mno=wchoice(NON_SPECIAL_NOS))
orders[-1]["bill_date"] = "2025-09-30"
# 私域 测试单
emit_order("私域", datetime(2025, 9, 20, 19, 0), mno=wchoice(NON_SPECIAL_NOS), flag="测试单")

# --- dup 6：同渠道+同订单号，支付时间±2h（窗口内）---
_safe = [r for r in matched_order_rows if W0 + timedelta(hours=3) <= r["pay_dt"] <= W1 - timedelta(hours=3)]
for src in rng.sample(_safe, 6):
    dup = dict(src)
    dup_pay = src["pay_dt"] + timedelta(hours=2)
    if dup_pay > W1 - timedelta(hours=1):
        dup_pay = src["pay_dt"] - timedelta(hours=2)
    dup["pay_dt"] = dup_pay
    dup["raw_time"] = iso_utc(dup_pay) if src["tz"] == "UTC" else fmt_dt(dup_pay)
    orders.append(dup)

# ============================================================
# 3. 附件02 浏览行为日志：matched219 + conflict14 + unmatched61 + excluded3 + dup5 = 302
# ============================================================
browse = []


def add_browse(member_no="", device="", btype=None, sku=None, dt=None, flag="正常"):
    if sku is None:
        sku, _ = pick_sku(rng)
    if btype is None:
        btype = rng.choices(BROWSE_TYPES, weights=BROWSE_TYPE_W, k=1)[0]
    browse.append({"bid": nid("BE"), "dt": dt or rand_dt(rng), "member_no": member_no,
                   "device": device, "btype": btype, "sku": sku, "cat": SKUS[sku], "flag": flag})
    return browse[-1]


# base 118：每名非冲突会员≥1条（保底覆盖），登录会员号
for mno in NON_SPECIAL_NOS:
    add_browse(member_no=mno, device=MEM[mno]["device"] or "")
# extra 101：70%会员号 / 30%仅设备号；HERO 保底6（加权池排除HERO）
_extra = []
for _ in range(95):
    _extra.append(wchoice(NON_SPECIAL_NOS, member_weights(NON_SPECIAL_NOS)))
for _ in range(6):
    _extra.append(HERO)
rng.shuffle(_extra)
for mno in _extra:
    m = MEM[mno]
    if rng.random() < 0.70 or not m["device"]:
        add_browse(member_no=mno, device=m["device"] or "")
    else:
        add_browse(member_no="", device=m["device"])
# conflict 14
for _ in range(14):
    add_browse(member_no="", device=CONFLICT_DEV)
# unmatched 61：DEV-V01~V08
for i, dev in enumerate(ANON_DEVICES):
    for _ in range(6 + (i % 4)):
        add_browse(member_no="", device=dev)
# excluded 3
add_browse(member_no=wchoice(NON_SPECIAL_NOS), dt=datetime(2025, 8, 31, 23, 40))
add_browse(member_no=wchoice(NON_SPECIAL_NOS), dt=datetime(2025, 10, 1, 0, 20))
add_browse(member_no=wchoice(NON_SPECIAL_NOS), flag="测试")
# dup 5：同会员+类型+SKU+同自然日，+30min（限白天避免跨日）
_safe_b = [b for b in browse if b["member_no"] and b["flag"] == "正常" and 1 <= b["dt"].hour <= 22]
for src in rng.sample(_safe_b, 5):
    dup = dict(src)
    dup["bid"] = nid("BE")
    dup["dt"] = src["dt"] + timedelta(minutes=30)
    browse.append(dup)

# ============================================================
# 4. 附件04 门店POS流水：matched71 + unmatched18 + excluded4 + dup2 = 95
# ============================================================
pos = []


def natural_day(gd, tod):
    gd_dt = datetime.strptime(gd, "%Y-%m-%d")
    hh, mm, ss = map(int, tod.split(":"))
    t = gd_dt + timedelta(hours=hh, minutes=mm, seconds=ss)
    if hh < POS_CUTOFF_H:
        t += timedelta(days=1)
    return t


def add_pos(gd, tod, member_no="", phone="", sku=None, flag="正常", rid=None):
    if sku is None:
        sku, cat = pick_sku(rng)
    else:
        cat = SKUS[sku]
    _seq["R"] += 1
    pos.append({"rid": rid or f"POS-2025-09-{_seq['R']:04d}", "store": rng.choice(STORES),
                "gd": gd, "tod": tod, "member_no": member_no, "phone": phone,
                "sku": sku, "cat": cat, "amount": price_for(cat, rng), "flag": flag})
    return pos[-1]


def pos_gd_tod(d, early=False):
    if early and rng.random() < 0.5:
        hh = rng.randrange(0, 4)
        return (d - timedelta(days=1)).strftime("%Y-%m-%d"), f"{hh:02d}:{rng.randrange(60):02d}:{rng.randrange(60):02d}"
    return d.strftime("%Y-%m-%d"), f"{rng.randrange(9, 21):02d}:{rng.randrange(60):02d}:{rng.randrange(60):02d}"


# matched 71：46会员卡号 + 25仅手机号（含2条营业日陷阱 + HERO×3）
_pos_specs = []
_t1, _t2 = rng.sample(SAFE_NOS, 2)
_pos_specs.append({"mno": _t1, "gd": "2025-08-31", "tod": "02:10:00", "path": "phone"})
_pos_specs.append({"mno": _t2, "gd": "2025-09-30", "tod": "23:50:00", "path": "phone"})
_bulk = []
for _ in range(65):
    _bulk.append(wchoice(NON_SPECIAL_NOS, member_weights(NON_SPECIAL_NOS)))
for _ in range(4):
    _bulk.append(HERO)
rng.shuffle(_bulk)
for mno in _bulk:
    d = W0 + timedelta(days=rng.randrange(30), hours=rng.randrange(24))
    gd, tod = pos_gd_tod(d, early=(rng.random() < 0.15))
    _pos_specs.append({"mno": mno, "gd": gd, "tod": tod, "path": "card" if len(_pos_specs) < 48 else "phone"})
matched_pos_rows = []
for sp in _pos_specs:
    m = MEM[sp["mno"]]
    if sp["path"] == "card":
        add_pos(sp["gd"], sp["tod"], member_no=sp["mno"], phone=m["phone"] if rng.random() < 0.5 else "")
    else:
        add_pos(sp["gd"], sp["tod"], member_no="", phone=m["phone"])
    matched_pos_rows.append(pos[-1])
# unmatched 18：匿名流水
for _ in range(18):
    d = W0 + timedelta(days=rng.randrange(30), hours=rng.randrange(9, 21))
    gd, tod = pos_gd_tod(d)
    add_pos(gd, tod)
# excluded 4：员工自购2 + 自然日越界2
for _ in range(2):
    d = W0 + timedelta(days=rng.randrange(30), hours=rng.randrange(10, 20))
    gd, tod = pos_gd_tod(d)
    add_pos(gd, tod, member_no=wchoice(NON_SPECIAL_NOS), flag="员工自购")
add_pos("2025-09-30", "01:20:00", member_no=wchoice(NON_SPECIAL_NOS))   # 自然日10-01 越界
add_pos("2025-08-31", "23:50:00", member_no=wchoice(NON_SPECIAL_NOS))   # 自然日8-31 越界
# dup 2：同小票号，时刻+15min（限10-20点避免跨日/跨 cutoff）
_safe_p = [p for p in matched_pos_rows if p["member_no"] or p["phone"]]
_safe_p = [p for p in _safe_p if 10 <= int(p["tod"][:2]) <= 20]
for src in rng.sample(_safe_p, 2):
    dup = dict(src)
    hh, mm, ss = map(int, src["tod"].split(":"))
    dup["tod"] = (datetime(2000, 1, 1, hh, mm, ss) + timedelta(minutes=15)).strftime("%H:%M:%S")
    pos.append(dup)

# ============================================================
# 5. 求解器（BD-001~010）
# ============================================================
def in_window(dt):
    return W0 <= dt <= W1


def solve_orders():
    chan_idx = {"天猫": tm_index, "京东": jd_index, "抖音": dy_index, "私域": wx_index}
    recs = []
    for r in orders:
        pay = parse_utc(r["raw_time"]) if r["tz"] == "UTC" else datetime.strptime(r["raw_time"], "%Y-%m-%d %H:%M:%S")
        rec = dict(r)
        rec["pay"] = pay
        recs.append(rec)
    kept, excluded = [], []
    for r in recs:
        (excluded if (r["flag"] == "测试单" or not in_window(r["pay"])) else kept).append(r)
    seen, dedup_kept, deduped = {}, [], []
    for r in sorted(kept, key=lambda x: x["pay"]):
        key = (r["channel"], r["ono"])
        if key in seen:
            deduped.append(r)
        else:
            seen[key] = r
            dedup_kept.append(r)
    matched, conflict, unmatched, order_member = [], [], [], {}
    for r in dedup_kept:
        idx = chan_idx[r["channel"]]
        mno = idx.get(r["cid"]) if r["cid"] else None
        if mno:
            matched.append((r, mno))
            order_member[r["ono"]] = mno
            continue
        ph = norm_phone(r["phone"])
        ms = phone_index.get(ph, set())
        if len(ms) > 1:
            conflict.append((r, sorted(ms)))
        elif len(ms) == 1:
            mm = next(iter(ms))
            matched.append((r, mm))
            order_member[r["ono"]] = mm
        else:
            unmatched.append((r, f"{r['channel']}·{r['cid'] or ph or '空标识'}"))
    return {"raw": len(orders), "excluded": excluded, "deduped": deduped, "valid": dedup_kept,
            "matched": matched, "conflict": conflict, "unmatched": unmatched, "order_member": order_member}


def solve_browse():
    recs = [dict(r) for r in browse]
    kept, excluded = [], []
    for r in recs:
        (excluded if (r["flag"] == "测试" or not in_window(r["dt"])) else kept).append(r)
    seen, dedup_kept, deduped = {}, [], []
    for r in sorted(kept, key=lambda x: x["dt"]):
        ukey = r["member_no"] or r["device"] or "空"
        key = (ukey, r["btype"], r["sku"], r["dt"].date())
        if key in seen:
            deduped.append(r)
        else:
            seen[key] = r
            dedup_kept.append(r)
    matched, conflict, unmatched = [], [], []
    for r in dedup_kept:
        mno = r["member_no"]
        if mno and mno in MEM:
            matched.append((r, mno))
            continue
        dev = r["device"]
        ms = device_index.get(dev, set()) if dev else set()
        if len(ms) > 1:
            conflict.append((r, sorted(ms)))
        elif len(ms) == 1:
            matched.append((r, next(iter(ms))))
        else:
            unmatched.append((r, dev or mno or "空标识"))
    return {"raw": len(browse), "excluded": excluded, "deduped": deduped, "valid": dedup_kept,
            "matched": matched, "conflict": conflict, "unmatched": unmatched}


def solve_svc(order_member):
    recs = [dict(r) for r in svc_placeholder]
    kept = [r for r in recs if in_window(r["dt"])]
    matched, conflict, unmatched = [], [], []
    for r in kept:
        ono = r["order_no"]
        if ono and ono in order_member:
            matched.append((r, order_member[ono]))
            continue
        ph = norm_phone(r["contact"])
        if re.fullmatch(r"1\d{10}", ph or ""):
            ms = phone_index.get(ph, set())
            if len(ms) > 1:
                conflict.append((r, sorted(ms)))
            elif len(ms) == 1:
                matched.append((r, next(iter(ms))))
            else:
                unmatched.append((r, ph))
        elif r["contact"] in wx_index:
            matched.append((r, wx_index[r["contact"]]))
        else:
            unmatched.append((r, r["contact"] or r["order_no"] or "空标识"))
    return {"raw": len(recs), "excluded": [], "deduped": [], "valid": kept,
            "matched": matched, "conflict": conflict, "unmatched": unmatched}


def solve_pos():
    recs = []
    for r in pos:
        rec = dict(r)
        rec["nat"] = natural_day(r["gd"], r["tod"])
        recs.append(rec)
    kept, excluded = [], []
    for r in recs:
        (excluded if (r["flag"] in ("测试", "员工自购") or not in_window(r["nat"])) else kept).append(r)
    seen, dedup_kept, deduped = {}, [], []
    for r in sorted(kept, key=lambda x: x["nat"]):
        if r["rid"] in seen:
            deduped.append(r)
        else:
            seen[r["rid"]] = r
            dedup_kept.append(r)
    matched, conflict, unmatched = [], [], []
    for r in dedup_kept:
        card = r["member_no"]
        if card and card in MEM:
            matched.append((r, card))
            continue
        ph = norm_phone(r["phone"])
        ms = phone_index.get(ph, set()) if ph else set()
        if len(ms) > 1:
            conflict.append((r, sorted(ms)))
        elif len(ms) == 1:
            matched.append((r, next(iter(ms))))
        else:
            unmatched.append((r, f"{r['store']}·匿名流水"))
    return {"raw": len(pos), "excluded": excluded, "deduped": deduped, "valid": dedup_kept,
            "matched": matched, "conflict": conflict, "unmatched": unmatched}


order_res = solve_orders()
browse_res = solve_browse()
pos_res = solve_pos()

# ============================================================
# 6. 附件03 客服咨询记录（依赖已匹配订单号池）62 = matched55 + conflict1 + unmatched6
# ============================================================
svc_placeholder = []
_seq["SV"] = 0
matched_onos = [r["ono"] for r, _ in order_res["matched"]]
unmatched_onos = [r["ono"] for r, _ in order_res["unmatched"]]
order_member = order_res["order_member"]


def add_svc(dt, channel, contact, order_no="", topic=None):
    svc_placeholder.append({"sid": nid("SV"), "dt": dt, "channel": channel,
                            "contact": contact, "order_no": order_no,
                            "topic": topic or rng.choice(SVC_TOPICS), "flag": "正常"})


# A 30 + priority 1：有效订单号归属；其中2条给 HERO 的订单
_hero_onos = [ono for ono, mno in order_member.items() if mno == HERO]
for i in range(30):
    ono = _hero_onos[i % len(_hero_onos)] if i < 2 and _hero_onos else rng.choice(matched_onos)
    contact = rng.choice([m["phone"] for m in rng.sample(members, 3)] + [MEM[wchoice(NON_SPECIAL_NOS)]["wx"]])
    add_svc(rand_dt(rng), rng.choice(["在线客服", "400热线", "企业微信"]), contact, order_no=ono)
# priority 1：订单号→X + 手机号→Y（不同）→ 归属X
_pX = rng.choice(matched_onos)
_pY = rng.choice([m for m in members if m["member_no"] != order_member[_pX] and m["member_no"] not in CONFLICT_DEV_MEMBERS])
add_svc(rand_dt(rng), "在线客服", _pY["phone"], order_no=_pX)
# B 14：无订单号，手机号匹配（含5条规范化变体）
_b_pool = [m["phone"] for m in members if m["member_no"] not in SPECIAL_EXCLUDE]
_b_phones = [MEM["MB-0055"]["phone"], MEM["MB-0056"]["phone"]] + rng.sample(_b_pool, 12)
for i, p in enumerate(_b_phones):
    contact = p
    if i < 5:
        contact = rng.choice(["+86" + p, "+86 " + p[:3] + " " + p[3:],
                              p[:3] + "-" + p[3:7] + "-" + p[7:], " " + p])
    add_svc(rand_dt(rng), rng.choice(["在线客服", "400热线", "企业微信"]), contact)
# C 10：无订单号，私域openid
for m in rng.sample([m for m in members if m["wx"]], 10):
    add_svc(rand_dt(rng), rng.choice(["在线客服", "企业微信"]), m["wx"])
# conflict 1：共享手机号
add_svc(rand_dt(rng), "400热线", CONFLICT_PHONE)
# unmatched 6
for _ in range(2):
    add_svc(rand_dt(rng), "在线客服", GUEST_PHONES[rng.randrange(len(GUEST_PHONES))],
            order_no=f"BO-9{rng.randrange(1000, 9999)}")
for _ in range(2):
    add_svc(rand_dt(rng), "400热线", GUEST_PHONES[rng.randrange(len(GUEST_PHONES))])
add_svc(rand_dt(rng), "在线客服", "", order_no=rng.choice(unmatched_onos))
add_svc(rand_dt(rng), "企业微信", f"wx_guest_{rng.randrange(16**6):06x}")

svc_res = solve_svc(order_member)

# ============================================================
# 7. 客户级聚合
# ============================================================
agg = {mno: {"orders": 0, "order_amt": 0, "ch": Counter(), "browse": 0, "svc": 0,
             "pos": 0, "pos_amt": 0, "cat": Counter(), "last": None, "sources": set()}
       for mno in MEMBER_NOS}
for r, mno in order_res["matched"]:
    a = agg[mno]
    a["orders"] += 1
    a["order_amt"] += r["amount"]
    a["ch"][r["channel"]] += 1
    a["cat"][r["cat"]] += 1
    a["sources"].add("交易订单")
    d = r["pay"].date()
    a["last"] = max(a["last"], d) if a["last"] else d
for r, mno in browse_res["matched"]:
    a = agg[mno]
    a["browse"] += 1
    a["cat"][r["cat"]] += 1
    a["sources"].add("浏览行为")
    a["last"] = max(a["last"], r["dt"].date()) if a["last"] else r["dt"].date()
for r, mno in svc_res["matched"]:
    a = agg[mno]
    a["svc"] += 1
    a["sources"].add("客服咨询")
    a["last"] = max(a["last"], r["dt"].date()) if a["last"] else r["dt"].date()
for r, mno in pos_res["matched"]:
    a = agg[mno]
    a["pos"] += 1
    a["pos_amt"] += r["amount"]
    a["cat"][r["cat"]] += 1
    a["sources"].add("门店POS")
    a["last"] = max(a["last"], r["nat"].date()) if a["last"] else r["nat"].date()


def top1_cat(counter):
    if not counter:
        return "—"
    best = max(counter.values())
    return [c for c in CATEGORIES if counter.get(c, 0) == best][0]


customer_rows = []
for mno in MEMBER_NOS:
    m = MEM[mno]
    a = agg[mno]
    note = f"共享设备{CONFLICT_DEV}致网页行为判冲突未归属" if mno in CONFLICT_DEV_MEMBERS else ""
    customer_rows.append({
        "member_no": mno, "phone": m["phone"], "life": m["life"], "level": m["level"],
        "orders": a["orders"], "order_amt": a["order_amt"],
        "ch": {c: a["ch"].get(c, 0) for c in CHANNELS},
        "browse": a["browse"], "svc": a["svc"], "pos": a["pos"], "pos_amt": a["pos_amt"],
        "n_sources": len(a["sources"]), "top1": top1_cat(a["cat"]),
        "last": a["last"].strftime("%Y-%m-%d") if a["last"] else "—",
        "total_events": a["orders"] + a["browse"] + a["svc"] + a["pos"], "note": note,
    })

# ============================================================
# 8. 写附件
# ============================================================
wb = openpyxl.Workbook()
rows = [[r["ono"], r["channel"], r["cid"] or "—", r["phone"], r["raw_time"], r["tz"],
         r["bill_date"] or "—", r["sku"], r["cat"], r["amount"], r["flag"]]
        for r in sorted(orders, key=lambda x: x["ono"])]
write_table(wb, "交易订单明细", f"{BRAND}全渠道交易订单明细（2025-09）",
            ["订单号", "渠道", "渠道会员标识", "收货手机号", "支付时间原文", "时间口径", "财务账期日", "SKU", "一级类目", "实付金额(元)", "数据标记"],
            rows, [18, 8, 22, 16, 20, 10, 12, 11, 10, 12, 10])
save_wb(wb, os.path.join(ATT, "附件01_全渠道交易订单明细.xlsx"))

wb = openpyxl.Workbook()
rows = [[r["bid"], fmt_dt(r["dt"]), r["member_no"] or "—", r["device"] or "—",
         r["btype"], r["sku"], r["cat"], r["flag"]] for r in sorted(browse, key=lambda x: x["bid"])]
write_table(wb, "浏览行为日志", f"{BRAND}私域小程序与APP浏览行为日志（2025-09）",
            ["行为ID", "时间戳(北京时间)", "登录会员号", "设备号", "事件类型", "SKU", "一级类目", "数据标记"],
            rows, [14, 20, 12, 12, 10, 11, 10, 10])
save_wb(wb, os.path.join(ATT, "附件02_浏览行为日志.xlsx"))

wb = openpyxl.Workbook()
rows = [[r["sid"], fmt_dt(r["dt"]), r["channel"], r["contact"] or "—",
         r["order_no"] or "—", r["topic"], r["flag"]] for r in sorted(svc_placeholder, key=lambda x: x["sid"])]
write_table(wb, "客服咨询记录", f"{BRAND}客服咨询记录（2025-09）",
            ["会话ID", "咨询时间(北京时间)", "渠道", "联系方式", "关联订单号", "咨询主题", "数据标记"],
            rows, [14, 20, 10, 22, 18, 24, 10])
save_wb(wb, os.path.join(ATT, "附件03_客服咨询记录.xlsx"))

wb = openpyxl.Workbook()
rows = [[r["rid"], r["store"], r["gd"], r["tod"], r["member_no"] or "—",
         r["phone"] or "—", r["sku"], r["cat"], r["amount"], r["flag"]] for r in sorted(pos, key=lambda x: x["rid"])]
write_table(wb, "门店POS流水", f"{BRAND}线下门店POS流水（2025-09，营业日口径）",
            ["小票号", "门店", "营业日", "交易时刻", "会员卡号", "会员手机号", "SKU", "一级类目", "金额(元)", "数据标记"],
            rows, [20, 22, 12, 10, 12, 16, 11, 10, 10, 10])
save_wb(wb, os.path.join(ATT, "附件04_门店POS流水.xlsx"))

wb = openpyxl.Workbook()
rows = [[m["member_no"], m["phone"], m["wx"], m["dy"] or "—", m["tm"] or "—", m["jd"] or "—",
         m["device"] or "—", m["life"], m["level"]] for m in members]
write_table(wb, "客户ID映射", f"{BRAND}客户ID映射与渠道绑定（唯一权威）",
            ["会员号", "手机号", "私域openid", "抖音openid", "天猫openid", "京东openid", "常用设备号", "生命周期阶段", "会员等级"],
            rows, [10, 14, 20, 20, 20, 20, 12, 14, 10])
BD_RULES = [
    ["BD-001", "整合窗口", "行为窗口=2025-09-01~2025-09-30（北京时间自然日，含首尾）。窗口外事件不进入有效集。"],
    ["BD-002", "时间口径换算", "统一换算为北京时间自然日后判定窗口。抖音订单导出为UTC（+0），+8小时换算；天猫/京东/私域订单、浏览、客服为北京时间；门店POS按「营业日+交易时刻」记录，营业日切分点为次日04:00——交易时刻00:00~03:59计入次一自然日（营业日+1），04:00~23:59计入营业日当日。京东订单「财务账期日」仅供对账，不作为行为归属口径，归属以支付时间换算后自然日为准。"],
    ["BD-003", "ID匹配优先级", "交易订单=渠道会员标识→收货手机号；浏览行为=登录会员号→设备号；门店POS=会员卡号→会员手机号；客服咨询=关联订单号（限已匹配订单）→联系方式（手机号/私域openid）。联系方式按BD-009规范化。"],
    ["BD-004", "唯一权威", "客户归属以本表「客户ID映射」工作表为唯一权威；映射表外标识值不得臆断归属。"],
    ["BD-005", "冲突判定", "同一标识值（手机号/设备号/openid/会员号）映射≥2个会员号时，该标识产生的事件判「冲突」，单独计数，不归属任何客户。"],
    ["BD-006", "去重", "交易订单同渠道+同订单号多行仅保留支付时间（换算后）最早1条（支付回调重复上报）；浏览同来源+同用户标识+同事件类型+同SKU+同自然日仅留1条；门店POS同小票号仅留1条；客服会话不去重。跨来源不去重。"],
    ["BD-007", "未识别处理", "无法匹配的事件归「未识别」，按匿名标识聚合统计，不强行归属。"],
    ["BD-008", "剔除", "窗口外事件、数据标记为「测试/测试单」的事件、门店POS数据标记为「员工自购」的流水整体剔除，不进入有效集。"],
    ["BD-009", "联系方式规范化", "手机号去除空格/短横线，+86或86前缀归一为11位手机号后匹配；邮箱统一转小写（本期客服未使用邮箱）。"],
    ["BD-010", "客服订单归属", "客服记录的关联订单号仅当该订单号属于附件01中已完成ID匹配的有效订单时，经订单归属对应客户；订单号缺失、无效或对应订单未识别时，转按联系方式匹配，仍无法匹配计入未识别。"],
]
write_table(wb, "整合规则", "行为数据整合规则 BD-001~010", ["规则号", "主题", "规则内容"], BD_RULES, [10, 16, 110])
DQ = [
    ["Q1", "匿名浏览设备DEV-V01~V08与未绑定渠道openid/会员标识不在映射表", "按BD-007归入未识别访客聚合，不强行归属"],
    ["Q2", "手机号13900005678与设备号DEV-CF01各指向2名会员（MB-0021/MB-0034、MB-0055/MB-0056）", "按BD-005判冲突单独计数，不归属任一客户"],
    ["Q3", "收货手机号与客服联系方式存在+86前缀、空格、短横线变体", "按BD-009规范化为11位手机号后匹配"],
    ["Q4", "窗口外事件、测试标记与门店员工自购流水需剔除（清单声称共13条）", "按BD-008剔除；实测12条，差异1条待数据团队复核"],
    ["Q5", "支付回调与埋点/POS重复上报", "按BD-006去重，保留时间最早1条"],
    ["Q6", "客服记录联系方式缺失、订单号无效或对应订单未识别", "按BD-010/BD-007计入未识别"],
]
write_table(wb, "数据质量问题", "已知数据质量问题清单 Q1~Q6（待核验）", ["编号", "问题描述", "预期处置口径"], DQ, [8, 70, 50])
rows = [[sku, cat] for sku, cat in SKUS.items()]
write_table(wb, "SKU类目映射", "SKU与一级类目映射", ["SKU", "一级类目"], rows, [14, 14])
save_wb(wb, os.path.join(ATT, "附件05_客户ID映射与整合规则.xlsx"))

# ============================================================
# 9. 交付物
# ============================================================
wb = openpyxl.Workbook()
src_stats = {"交易订单": order_res, "浏览行为": browse_res, "客服咨询": svc_res, "门店POS": pos_res}
funnel = {}
for name, res in src_stats.items():
    v = len(res["valid"])
    funnel[name] = {"raw": res["raw"], "excluded": len(res["excluded"]), "deduped": len(res["deduped"]),
                    "valid": v, "matched": len(res["matched"]), "conflict": len(res["conflict"]),
                    "unmatched": len(res["unmatched"]), "rate": len(res["matched"]) / v if v else 0}
tot = {k: sum(funnel[s][k] for s in funnel) for k in ["raw", "excluded", "deduped", "valid", "matched", "conflict", "unmatched"]}
tot["rate"] = tot["matched"] / tot["valid"]

rows = [[cr["member_no"], cr["phone"], cr["life"], cr["level"], cr["orders"], cr["order_amt"],
         cr["ch"]["天猫"], cr["ch"]["京东"], cr["ch"]["抖音"], cr["ch"]["私域"], cr["browse"], cr["svc"],
         cr["pos"], cr["pos_amt"], cr["n_sources"], cr["top1"], cr["last"], cr["total_events"], cr["note"]]
        for cr in customer_rows]
write_table(wb, "客户行为汇总", f"{BRAND}客户行为汇总（2025-09，已匹配事件口径）",
            ["会员号", "手机号", "生命周期阶段", "会员等级", "交易订单数", "交易金额(元)", "天猫", "京东", "抖音", "私域",
             "浏览事件数", "客服咨询数", "门店POS次数", "POS金额(元)", "行为来源数", "兴趣类目TOP1", "最近行为日期", "窗口行为总数", "数据备注"],
            rows, [10, 14, 14, 10, 11, 12, 8, 8, 8, 8, 11, 11, 12, 12, 11, 12, 12, 12, 32])

rows = []
for name in ["交易订单", "浏览行为", "客服咨询", "门店POS"]:
    f = funnel[name]
    rows.append([name, f["raw"], f["excluded"], f["deduped"], f["valid"], f["matched"], f["conflict"], f["unmatched"], f"{f['rate']*100:.1f}%"])
rows.append(["合计", tot["raw"], tot["excluded"], tot["deduped"], tot["valid"], tot["matched"], tot["conflict"], tot["unmatched"], f"{tot['rate']*100:.1f}%"])
write_table(wb, "分源匹配漏斗", "分源清洗漏斗与匹配率（分母=有效事件）",
            ["来源", "原始事件", "BD-008剔除", "BD-006去重", "有效事件", "已匹配", "冲突", "未识别", "匹配率"],
            rows, [12, 10, 10, 10, 10, 10, 8, 8, 10])

rows = []
for name, res in src_stats.items():
    cnt = Counter()
    mmap = defaultdict(set)
    for r, ms in res["conflict"]:
        key = r.get("device") or norm_phone(r.get("phone") or r.get("contact") or "") or r.get("cid") or "空标识"
        cnt[key] += 1
        for x in ms:
            mmap[key].add(x)
    for key, c in cnt.items():
        rows.append(["冲突", key, name, c, f"标识映射{'、'.join(sorted(mmap[key]))}，按BD-005不归属"])
for name, res in src_stats.items():
    for key, c in Counter(k for _, k in res["unmatched"]).most_common():
        rows.append(["未识别", key, name, c, "按BD-007归入未识别访客"])
write_table(wb, "未识别与冲突清单", "冲突标识与未识别事件聚合",
            ["类别", "标识/键值", "来源", "事件数", "说明"], rows, [10, 30, 10, 8, 50])

rows = [
    ["整合窗口", "2025-09-01~2025-09-30（北京时间自然日，含首尾）"],
    ["时间口径", "抖音订单UTC+8换算；京东账期日不作归属口径；POS营业日04:00切分换算自然日"],
    ["ID优先级", "交易=渠道标识→手机号；浏览=会员号→设备号；POS=会员卡号→手机号；客服=订单号→联系方式"],
    ["匹配率口径", "已匹配÷有效事件（剔除与去重后）；有效=已匹配+冲突+未识别"],
    ["剔除明细", f"交易{len(order_res['excluded'])}+浏览{len(browse_res['excluded'])}+客服0+POS{len(pos_res['excluded'])}=合计{tot['excluded']}"],
    ["去重明细", f"交易{len(order_res['deduped'])}+浏览{len(browse_res['deduped'])}+POS{len(pos_res['deduped'])}=合计{tot['deduped']}"],
    ["冲突标识", f"设备号{CONFLICT_DEV}（浏览{len(browse_res['conflict'])}条→{'/'.join(CONFLICT_DEV_MEMBERS)}）；手机号{CONFLICT_PHONE}（交易{len(order_res['conflict'])}条+客服{len(svc_res['conflict'])}条→{'/'.join(CONFLICT_PHONE_MEMBERS)}）"],
    ["Q1~Q6处置", "Q1/Q6未识别聚合、Q2冲突判定、Q3联系方式规范化、Q4剔除（清单称13条实测12条，差异1条）、Q5去重均已执行；详见附件05数据质量问题清单"],
    ["口径局限", "匹配率受渠道账号绑定率与匿名流量影响；跨设备同人识别未覆盖；客服仅记录联系方式维度未做内容分类"],
]
write_table(wb, "口径与数据质量说明", "整合口径与数据质量问题处置", ["项目", "说明"], rows, [16, 120])
save_wb(wb, os.path.join(DEL, f"{BRAND}2025年9月全渠道客户行为数据整合报告.xlsx"))

# ============================================================
# 10. stats.json
# ============================================================
def res_brief(res):
    v = len(res["valid"])
    return {"raw": res["raw"], "excluded": len(res["excluded"]), "deduped": len(res["deduped"]),
            "valid": v, "matched": len(res["matched"]), "conflict": len(res["conflict"]),
            "unmatched": len(res["unmatched"]),
            "match_rate": round(len(res["matched"]) / v, 4) if v else 0}


src_count_dist = Counter(cr["n_sources"] for cr in customer_rows)
top1_dist = Counter(cr["top1"] for cr in customer_rows)
hero_row = next(cr for cr in customer_rows if cr["member_no"] == HERO)
max_ev = max(customer_rows, key=lambda c: c["total_events"])

stats = {
    "tid": TID, "brand": BRAND, "window": "2025-09-01~2025-09-30", "n_members": len(members),
    "funnel": {k: {**v, "match_rate_pct": round(v["rate"] * 100, 1)} for k, v in funnel.items()},
    "totals": {**{k: tot[k] for k in ["raw", "excluded", "deduped", "valid", "matched", "conflict", "unmatched"]},
               "match_rate_pct": round(tot["rate"] * 100, 1)},
    "conflict_detail": [
        {"key": CONFLICT_DEV, "source": "浏览行为", "members": CONFLICT_DEV_MEMBERS, "count": len(browse_res["conflict"])},
        {"key": CONFLICT_PHONE, "source": "交易订单", "members": CONFLICT_PHONE_MEMBERS, "count": len(order_res["conflict"])},
        {"key": CONFLICT_PHONE, "source": "客服咨询", "members": CONFLICT_PHONE_MEMBERS, "count": len(svc_res["conflict"])},
    ],
    "unmatched_summary": {name: dict(Counter(k for _, k in res["unmatched"])) for name, res in src_stats.items()},
    "boundary_cases": [
        {"case": "抖音UTC入窗口", "raw": "2025-08-31T16:20:00Z", "beijing": "2025-09-01 00:20", "result": "计入窗口"},
        {"case": "抖音UTC越界", "raw": "2025-09-30T17:30:00Z", "beijing": "2025-10-01 01:30", "result": "BD-008剔除"},
        {"case": "京东账期陷阱", "raw": "支付2025-10-01 00:30/账期2025-09-30", "result": "按支付时间越界剔除"},
        {"case": "POS营业日入窗口", "raw": "营业日2025-08-31 时刻02:10", "natural": "2025-09-01", "result": "计入窗口"},
        {"case": "POS营业日越界", "raw": "营业日2025-09-30 时刻01:20", "natural": "2025-10-01", "result": "BD-008剔除"},
    ],
    "customer_agg": {
        "n_customers": len(customer_rows),
        "source_count_dist": {str(k): v for k, v in sorted(src_count_dist.items())},
        "top1_dist": dict(top1_dist),
        "hero": {"member_no": HERO, "total_events": hero_row["total_events"],
                 "n_sources": hero_row["n_sources"], "last": hero_row["last"], "top1": hero_row["top1"]},
        "max_events_customer": {"member_no": max_ev["member_no"], "total_events": max_ev["total_events"]},
        "zero_sku_customers": [cr["member_no"] for cr in customer_rows if cr["top1"] == "—"],
        "all_covered": all(cr["total_events"] > 0 for cr in customer_rows),
    },
    "per_source": {name: res_brief(res) for name, res in src_stats.items()},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: orders={len(orders)} browse={len(browse)} svc={len(svc_placeholder)} pos={len(pos)}")
print("funnel:", {k: f"{v['matched']}/{v['valid']}={v['rate']*100:.1f}%" for k, v in funnel.items()})
print("totals:", {k: tot[k] for k in ["raw", "excluded", "deduped", "valid", "matched", "conflict", "unmatched"]},
      f"rate={tot['rate']*100:.1f}%")
print("customers:", len(customer_rows), "src_dist:", dict(src_count_dist), "top1:", dict(top1_dist))
print("hero:", stats["customer_agg"]["hero"], "max:", stats["customer_agg"]["max_events_customer"],
      "zero_sku:", stats["customer_agg"]["zero_sku_customers"], "all_covered:", stats["customer_agg"]["all_covered"])
