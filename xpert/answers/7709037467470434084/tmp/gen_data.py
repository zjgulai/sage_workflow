#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467470434084 沉睡会员召回战役增量评估（短信+push全渠道，实验组/对照组）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
import random
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037467470434084"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
SNAP_DATE = date(2026, 11, 1)      # 会员池快照基准日
TOUCH_DATE = date(2026, 11, 8)     # 首轮触达日（双11启动日）
WAVE2_DATE = date(2026, 11, 13)    # 追加触达日（首触后第5日）
WIN_START = date(2026, 11, 8)      # 观察窗起
WIN_END = date(2026, 11, 21)       # 观察窗止（14天含首尾）
EARLY_END = date(2026, 11, 12)     # 追加触达判定：首触后5日内无有效订单
DORM_MIN = 90                      # 沉睡判定阈值（天）
SMS_PRICE = Decimal("0.05")
PUSH_PRICE = Decimal("0.01")
COUPON_AMT = Decimal("25.00")      # 沉睡召回券 满99减25
FIXED_A, FIXED_B = Decimal("1200.00"), Decimal("800.00")  # 供应商平台服务费/策划创意费
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def iso(d): return d.date().isoformat() if isinstance(d, datetime) else d.isoformat()

# ---------- 分层定义：沉睡层级×价值层级 = 9层 ----------
DORMS = {"L1": ("轻度沉睡", 90, 179), "L2": ("中度沉睡", 180, 364), "L3": ("重度沉睡", 365, 730)}
VALS = {"V1": ("高价值", 3000.0, 12000.0), "V2": ("中价值", 1000.0, 2999.99), "V3": ("低价值", 150.0, 999.99)}
STRATA = [(dc, vc) for dc in ("L1", "L2", "L3") for vc in ("V1", "V2", "V3")]
# 每层快照80家：纳入72家（实验组36+对照组36）+排除8家
PER_STRATUM = 80
# 分层转化设计数（对照组自然转化 / 实验组召回转化），每格36人
CONV = {
    ("L1","V1"):(3,8), ("L1","V2"):(3,7), ("L1","V3"):(2,6),
    ("L2","V1"):(2,6), ("L2","V2"):(2,5), ("L2","V3"):(2,5),
    ("L3","V1"):(2,4), ("L3","V2"):(1,4), ("L3","V3"):(1,2),
}
EXCL_REASONS = ["在途订单未完成","在途订单未完成","客诉处理中","客诉处理中",
                "同期活动命中","会员状态异常","会员状态异常","触达通道不可用"]
ORDER_SOURCES = [("棉朵APP",0.40),("微信小程序",0.28),("天猫旗舰店",0.20),("京东旗舰店",0.07),("线下门店",0.05)]
DAY_W = [14,12,10,9,8,7,6,5,4,3.5,3,2.5,2,1.5]   # 观察窗14天下单权重（召回效应随时间衰减）
N_ORD_PER_CONV = [(1,0.55),(2,0.30),(3,0.15)]
VALID_STATUS = ("已完成","已发货","运输中")
AMT_RANGE = {"V1":(380,680),"V2":(220,430),"V3":(120,270)}

rng = random.Random(20261108)
def pick_weighted(pairs, r):
    acc = 0.0
    for v, w in pairs:
        acc += w
        if r < acc: return v
    return pairs[-1][0]

# ---------- 会员池生成 ----------
MEMBERS = []
mid = 0
for dc, vc in STRATA:
    dname, dmin, dmax = DORMS[dc]
    vname, vlo, vhi = VALS[vc]
    roles = ["实验组"]*36 + ["对照组"]*36 + ["排除"]*8
    rng.shuffle(roles)
    excl_iter = iter(EXCL_REASONS)
    for role in roles:
        mid += 1
        dorm_days = rng.randint(dmin, dmax)
        last_date = SNAP_DATE - timedelta(days=dorm_days)
        gmv = round(rng.uniform(vlo, vhi), 2)
        hist_orders = max(1, int(round(gmv / rng.uniform(300, 420))))
        m = dict(id=f"MB-{mid:04d}", dorm=dorm_days, last_date=last_date,
                 hist_gmv=D(gmv), hist_orders=hist_orders,
                 dorm_code=dc, dorm_name=dname, val_code=vc, val_name=vname)
        if role == "排除":
            m.update(included=False, reason=next(excl_iter), group="未分组",
                     converted=False, excl_conv=False)
        else:
            m.update(included=True, reason="", group=role,
                     converted=False, excl_conv=False)
        MEMBERS.append(m)
assert len(MEMBERS) == 720 and mid == 720

# 分层内抽取转化会员（确定性目标数，保证分层梯度可复盘）
for dc, vc in STRATA:
    c_k, t_k = CONV[(dc, vc)]
    for grp, k in (("对照组", c_k), ("实验组", t_k)):
        pool = [m for m in MEMBERS if m["dorm_code"] == dc and m["val_code"] == vc and m["group"] == grp]
        assert len(pool) == 36, (dc, vc, grp, len(pool))
        for m in rng.sample(pool, k):
            m["converted"] = True

# 排除会员中仍有自然复购的判例（测试排除口径不得混入实验统计）
excl_pool = [m for m in MEMBERS if not m["included"]]
for m in rng.sample(excl_pool, 10):
    m["excl_conv"] = True

VALID_MEMBERS = [m for m in MEMBERS if m["included"]]
T_MEMBERS = [m for m in VALID_MEMBERS if m["group"] == "实验组"]
C_MEMBERS = [m for m in VALID_MEMBERS if m["group"] == "对照组"]
N_T, N_C = len(T_MEMBERS), len(C_MEMBERS)
T_CONV_N = sum(1 for m in T_MEMBERS if m["converted"])
C_CONV_N = sum(1 for m in C_MEMBERS if m["converted"])
assert (N_T, N_C, T_CONV_N, C_CONV_N) == (324, 324, 47, 18), (N_T, N_C, T_CONV_N, C_CONV_N)
assert sum(CONV[k][0] for k in STRATA) == C_CONV_N and sum(CONV[k][1] for k in STRATA) == T_CONV_N
for dc, vc in STRATA:
    blk = [m for m in MEMBERS if m["dorm_code"] == dc and m["val_code"] == vc]
    inc = [m for m in blk if m["included"]]
    assert len(blk) == 80 and len(inc) == 72
    assert sum(1 for m in inc if m["group"] == "实验组") == 36
    assert sum(1 for m in inc if m["group"] == "对照组") == 36
    assert sum(1 for m in blk if not m["included"]) == 8
EXCL_CNT = Counter(m["reason"] for m in MEMBERS if not m["included"])
assert EXCL_CNT == Counter({"在途订单未完成":18,"客诉处理中":18,"同期活动命中":9,
                             "会员状态异常":18,"触达通道不可用":9}), EXCL_CNT

# ---------- 观察窗订单生成 ----------
ORDERS = []
oid = 0
def order_amount(vc):
    lo, hi = AMT_RANGE[vc]
    return int(round(rng.uniform(lo, hi)))
def order_status(offset):
    r = rng.random()
    if offset <= 9:
        return "已完成" if r < 0.82 else ("已发货" if r < 0.95 else "运输中")
    return "已完成" if r < 0.45 else ("已发货" if r < 0.75 else "运输中")
def add_order(m, status, offset, amount=None, coupon=Decimal("0.00")):
    global oid
    oid += 1
    dt = datetime(2026, 11, 8, rng.randint(8, 22), rng.randint(0, 59)) + timedelta(days=offset)
    amt = D(amount if amount is not None else order_amount(m["val_code"]))
    if status == "已取消":
        cost, marg = Decimal("0.00"), Decimal("0.00")
    elif status == "全额退款":
        cost, marg = amt, Decimal("0.00")
    else:
        cost = money(amt * D(rng.uniform(0.55, 0.65)))
        marg = money(amt - cost)
    ORDERS.append(dict(id=f"DD-{oid:04d}", mid=m["id"], dt=dt, status=status,
                       paid=amt, cost=cost, margin=marg, coupon=D(coupon),
                       source=pick_weighted(ORDER_SOURCES, rng.random()),
                       valid=status in VALID_STATUS))

for m in MEMBERS:
    if m["included"] and m["converted"]:
        n_ord = pick_weighted(N_ORD_PER_CONV, rng.random())
        for _ in range(n_ord):
            off = rng.choices(range(14), weights=DAY_W)[0]
            coup = COUPON_AMT if (m["group"] == "实验组" and rng.random() < 0.65) else Decimal("0.00")
            add_order(m, order_status(off), off, coupon=coup)
    elif (not m["included"]) and m["excl_conv"]:
        off = rng.choices(range(14), weights=DAY_W)[0]
        add_order(m, order_status(off), off)
# 噪声订单：取消/全额退款，不产生有效转化
noise_members = rng.sample(MEMBERS, 12)
for i, m in enumerate(noise_members):
    off = rng.choices(range(14), weights=DAY_W)[0]
    if i % 2 == 0:
        add_order(m, "已取消", off, amount=0)
    else:
        add_order(m, "全额退款", off)
ORDERS.sort(key=lambda o: o["dt"])
N_ORDERS = len(ORDERS)
VALID_ORDERS = [o for o in ORDERS if o["valid"]]
assert N_ORDERS > 100

# ---------- 触达记录生成（实验组：W1短信+push全员，W2短信追加未首触转化者） ----------
MID2GROUP = {m["id"]: m["group"] for m in MEMBERS}
early_conv = set()
for o in VALID_ORDERS:
    if o["dt"].date() <= EARLY_END and MID2GROUP.get(o["mid"]) == "实验组":
        early_conv.add(o["mid"])
WAVE2 = [m for m in T_MEMBERS if m["id"] not in early_conv]
TOUCHES = []
tid = 0
def add_touch(m, wave, dte, channel, content, price):
    global tid
    tid += 1
    TOUCHES.append(dict(id=f"TD-{tid:04d}", mid=m["id"], wave=wave, date=dte,
                        channel=channel, content=content, price=D(price)))
W1_SMS = "【棉朵BloomBaby】沉睡会员专属召回：满99减25券已到账，11月21日截止"
W1_PUSH = "BloomBaby：您的专属召回优惠券待使用，点击领取"
W2_SMS = "【棉朵BloomBaby】最后提醒：沉睡召回券将于24小时后失效"
for m in T_MEMBERS:
    add_touch(m, "W1首轮", TOUCH_DATE, "短信", W1_SMS, SMS_PRICE)
    add_touch(m, "W1首轮", TOUCH_DATE, "APP推送", W1_PUSH, PUSH_PRICE)
for m in WAVE2:
    add_touch(m, "W2追加", WAVE2_DATE, "短信", W2_SMS, SMS_PRICE)
N_TOUCHES = len(TOUCHES)
SMS_N = sum(1 for t in TOUCHES if t["channel"] == "短信")
PUSH_N = sum(1 for t in TOUCHES if t["channel"] == "APP推送")
assert (SMS_N, PUSH_N, N_TOUCHES) == (N_T + len(WAVE2), N_T, N_T * 2 + len(WAVE2))

# ---------- 聚合实算 ----------
def member_window_stats(m):
    os_ = [o for o in ORDERS if o["mid"] == m["id"] and o["valid"]]
    return dict(orders=len(os_),
                gmv=money(sum((o["paid"] for o in os_), Decimal("0.00"))),
                margin=money(sum((o["margin"] for o in os_), Decimal("0.00"))),
                coupon=money(sum((o["coupon"] for o in os_), Decimal("0.00"))))
MSTATS = {m["id"]: member_window_stats(m) for m in VALID_MEMBERS}

def grp_stats(group):
    ms = [m for m in VALID_MEMBERS if m["group"] == group]
    conv = [m for m in ms if m["converted"]]
    return dict(n=len(ms), conv=len(conv),
                orders=sum(MSTATS[m["id"]]["orders"] for m in ms),
                gmv=money(sum((MSTATS[m["id"]]["gmv"] for m in ms), Decimal("0.00"))),
                margin=money(sum((MSTATS[m["id"]]["margin"] for m in ms), Decimal("0.00"))),
                coupon=money(sum((MSTATS[m["id"]]["coupon"] for m in ms), Decimal("0.00"))))
T_ST, C_ST = grp_stats("实验组"), grp_stats("对照组")
assert (T_ST["n"], C_ST["n"], T_ST["conv"], C_ST["conv"]) == (324, 324, 47, 18)

# 增量 = T_x - T_n*C_x/C_n（与公式 B-C*C/D 同序求值）
INC_PERSONS = T_ST["conv"] - T_ST["n"] * C_ST["conv"] / C_ST["n"]
INC_GMV = float(T_ST["gmv"]) - T_ST["n"] * float(C_ST["gmv"]) / C_ST["n"]
INC_MARGIN = float(T_ST["margin"]) - T_ST["n"] * float(C_ST["margin"]) / C_ST["n"]
T_RATE = T_ST["conv"] / T_ST["n"]
C_RATE = C_ST["conv"] / C_ST["n"]
INC_RATE = T_RATE - C_RATE

# 分层聚合
STRAT_STATS = {}
for dc, vc in STRATA:
    row = {}
    for grp, tag in (("实验组", "t"), ("对照组", "c")):
        ms = [m for m in VALID_MEMBERS if m["group"] == grp and m["dorm_code"] == dc and m["val_code"] == vc]
        conv = [m for m in ms if m["converted"]]
        row[tag] = dict(n=len(ms), conv=len(conv),
                        gmv=money(sum((MSTATS[m["id"]]["gmv"] for m in ms), Decimal("0.00"))),
                        margin=money(sum((MSTATS[m["id"]]["margin"] for m in ms), Decimal("0.00"))),
                        coupon=money(sum((MSTATS[m["id"]]["coupon"] for m in ms), Decimal("0.00"))))
    t, c = row["t"], row["c"]
    row["inc_persons"] = t["conv"] - t["n"] * c["conv"] / c["n"]
    row["inc_gmv"] = float(t["gmv"]) - t["n"] * float(c["gmv"]) / c["n"]
    row["inc_margin"] = float(t["margin"]) - t["n"] * float(c["margin"]) / c["n"]
    row["inc_rate"] = (t["conv"] / t["n"]) - (c["conv"] / c["n"]) if t["n"] and c["n"] else 0.0
    STRAT_STATS[(dc, vc)] = row
assert abs(sum(s["inc_persons"] for s in STRAT_STATS.values()) - INC_PERSONS) < 1e-6
assert abs(sum(s["inc_gmv"] for s in STRAT_STATS.values()) - INC_GMV) < 0.02
assert abs(sum(s["inc_margin"] for s in STRAT_STATS.values()) - INC_MARGIN) < 0.02

# 成本与ROI
SMS_COST = money(sum((t["price"] for t in TOUCHES if t["channel"] == "短信"), Decimal("0.00")))
PUSH_COST = money(sum((t["price"] for t in TOUCHES if t["channel"] == "APP推送"), Decimal("0.00")))
FIXED_COST = FIXED_A + FIXED_B
TOTAL_COST = money(SMS_COST + PUSH_COST + FIXED_COST)
COUPON_TOTAL = money(sum((o["coupon"] for o in VALID_ORDERS if o["mid"] in {m["id"] for m in T_MEMBERS}), Decimal("0.00")))
COUPON_ORDERS = sum(1 for o in VALID_ORDERS if o["coupon"] > 0 and o["mid"] in {m["id"] for m in T_MEMBERS})
ROI_MARGIN = INC_MARGIN / float(TOTAL_COST)
NET_MARGIN = INC_MARGIN - float(TOTAL_COST)
ROI_GMV = INC_GMV / float(TOTAL_COST)

# 订单级勾稽
ORD_PAID = money(sum((o["paid"] for o in ORDERS), Decimal("0.00")))
ORD_COST = money(sum((o["cost"] for o in ORDERS), Decimal("0.00")))
ORD_MARGIN = money(sum((o["margin"] for o in ORDERS), Decimal("0.00")))
ORD_VALID_N = len(VALID_ORDERS)
ORD_NOISE_N = N_ORDERS - ORD_VALID_N
ORD_BY_GROUP = {"实验组": 0, "对照组": 0, "未分组": 0}
for o in VALID_ORDERS:
    ORD_BY_GROUP[MID2GROUP.get(o["mid"], "未分组")] += 1
assert ORD_BY_GROUP["未分组"] == 10, ORD_BY_GROUP   # 排除会员自然复购10笔
assert ORD_BY_GROUP["实验组"] + ORD_BY_GROUP["对照组"] + ORD_BY_GROUP["未分组"] == ORD_VALID_N
MEMBER_GMV_CHECK = {g: float(sum((MSTATS[m["id"]]["gmv"] for m in VALID_MEMBERS if m["group"] == g), Decimal("0.00"))) for g in ("实验组","对照组")}
ORDER_GMV_CHECK = {g: float(money(sum((o["paid"] for o in VALID_ORDERS if MID2GROUP.get(o["mid"]) == g), Decimal("0.00")))) for g in ("实验组","对照组")}
assert abs(MEMBER_GMV_CHECK["实验组"] - ORDER_GMV_CHECK["实验组"]) < 0.005
assert abs(MEMBER_GMV_CHECK["对照组"] - ORDER_GMV_CHECK["对照组"]) < 0.005

CLOSURE_DIFFS = {
    "member_total": len(MEMBERS) - 720,
    "included_total": len(VALID_MEMBERS) - 648,
    "excluded_total": len(MEMBERS) - len(VALID_MEMBERS) - 72,
    "group_split": N_T + N_C - len(VALID_MEMBERS),
    "stratum_included": sum(1 for m in MEMBERS if m["included"]) - 648,
    "order_split": N_ORDERS - (ORD_VALID_N + ORD_NOISE_N),
    "order_money_bridge": float(ORD_PAID - ORD_COST - ORD_MARGIN),
    "coupon_scope": float(sum((o["coupon"] for o in ORDERS if o["coupon"] > 0 and o["mid"] not in {m["id"] for m in T_MEMBERS}), Decimal("0.00"))),
    "increment_persons_strat": sum(s["inc_persons"] for s in STRAT_STATS.values()) - INC_PERSONS,
    "touch_split": N_TOUCHES - (SMS_N + PUSH_N),
    "touch_cost_bridge": float(SMS_COST + PUSH_COST + FIXED_COST - TOTAL_COST),
}
assert all(abs(v) < 1e-6 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, ROI4 = '0.00', '0.000000%', '#,##0', '0.000000', '0.0000'
DTF = 'yyyy-mm-dd hh:mm'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)
def _crit_match(value, crit):
    if isinstance(crit, str):
        m = re.match(r'^(>=|<=|<>|==|>|<)(.+)$', crit, re.S)
        if m:
            op, rhs = m.group(1), m.group(2).strip()
            try: thr = float(rhs)
            except (ValueError, TypeError): thr = rhs
            if _num(thr) and _num(value):
                return {">=": value >= thr, "<=": value <= thr, "<>": value != thr,
                        "==": value == thr, ">": value > thr, "<": value < thr}[op]
            if _num(value) and not _num(thr):
                return op == "<>"
            sv = excel_text(value)
            ts = thr if isinstance(thr, str) else excel_text(thr)
            return {">=": sv >= ts, "<=": sv <= ts, "<>": sv != ts,
                    "==": sv == ts, ">": sv > ts, "<": sv < ts}[op]
    return value == crit
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if _crit_match(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if _crit_match(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def _xifs_agg(fn, empty, *args):
    arng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    vals = [arng[i] for i in range(len(arng))
            if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria))]
    return fn(vals) if vals else empty
def xaverageifs(*args):
    return _xifs_agg(lambda xs: sum(float(x) for x in xs) / len(xs), 0, *args)
def xmaxifs(*args): return _xifs_agg(lambda xs: max(float(x) for x in xs), 0, *args)
def xminifs(*args): return _xifs_agg(lambda xs: min(float(x) for x in xs), 0, *args)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if _num(value) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'AVERAGEIFS': xaverageifs, 'MAXIFS': xmaxifs, 'MINIFS': xminifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "召回任务书", f"{ENTITY} · 沉睡会员召回战役增量评估任务书", ["项目", "内容"], [
    ["评估主体", f"{COMPANY}（品牌：{ENTITY}）会员体系"],
    ["战役名称", "沉睡会员召回战役（短信+APP推送全渠道）"],
    ["会员池快照基准日", SNAP_DATE.isoformat()],
    ["首轮触达日", TOUCH_DATE.isoformat() + "（双11启动日）"],
    ["追加触达日", WAVE2_DATE.isoformat() + "（首触后第5日，对首触后5日内无有效订单的实验组会员追加1条短信）"],
    ["观察窗", WIN_START.isoformat() + "至" + WIN_END.isoformat() + "（14天，含首尾）"],
    ["实验设计", "沉睡层级×价值层级9层内随机1:1分组；实验组短信+APP推送召回，对照组不触达"],
    ["输出", "沉睡会员召回增量评估报告.xlsx（增量评估口径/分层复盘/ROI核算/数据质量核验）"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [24, 116])
sheet_table(wb, "增量评估口径", f"{ENTITY} · 增量评估口径", ["指标", "口径", "公式/判定"], [
    ["有效订单", "订单状态∈{已完成,已发货,运输中}；已取消与全额退款不计", "附件04订单台账"],
    ["观察窗订单", "下单时间∈[2026-11-08,2026-11-21]；附件04已按窗口过滤", "下单时间日期判定"],
    ["转化会员", "观察窗内≥1笔有效订单的纳入实验会员", "有效订单数>0"],
    ["转化率", "转化会员数÷组内会员数", "分子分母同组"],
    ["增量人数", "实验组转化数-实验组人数×对照组转化率", "对照组自然复购率为基线"],
    ["增量GMV", "实验组窗口GMV-实验组人数×对照组人均窗口GMV", "对照组人均=对照组GMV÷对照组人数"],
    ["增量毛利", "实验组窗口毛利-实验组人数×对照组人均窗口毛利", "毛利=实付金额-商品成本"],
    ["增量转化率", "实验组转化率-对照组转化率", "百分点差，百分数口径"],
    ["召回总成本", "短信费+APP推送费+固定服务成本", "短信0.05元/条、推送0.01元/条、固定2000.00元"],
    ["ROI", "增量毛利÷召回总成本；净收益=增量毛利-召回总成本", "另列增量GMV÷召回总成本"],
    ["召回券让利", "「沉睡召回券」满99减25核销优惠计入实付折让", "已体现在订单实付与毛利中，不重复计入成本"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位；率与增量6位小数", "百分比格式0.000000%"]], [16, 60, 84])
sheet_table(wb, "分层与排除规则", f"{ENTITY} · 分层、排除与触达规则", ["规则", "口径", "阈值/判定"], [
    ["沉睡层级", "快照基准日-末次有效订单日=沉睡天数", "L1轻度90~179天；L2中度180~364天；L3重度≥365天"],
    ["价值层级", "历史累计GMV（快照基准日）", "V1高价值≥3000元；V2中价值1000~2999.99元；V3低价值<1000元"],
    ["分组", "每层内随机1:1；实验组=短信+APP推送，对照组=不触达", "排除规则适用于双方，保证两组可比"],
    ["排除E1", "快照日存在未完成订单（在途/待收货/售后中）", "不纳入实验"],
    ["排除E2", "存在进行中客诉（投诉状态=处理中/待回复）", "不纳入实验"],
    ["排除E3", "同期其他召回/营销活动命中（实验污染）", "不纳入实验"],
    ["排除E4", "会员状态异常（冻结/注销/黑名单）", "不纳入实验"],
    ["排除E5", "触达通道全不可用（短信退订且APP推送关闭）", "不纳入实验"],
    ["触达成本", "短信0.05元/条；APP推送0.01元/条", "按实际触达条数计"],
    ["固定成本", "供应商平台服务费1200.00元+活动策划与创意费800.00元", "合计2000.00元"],
    ["追加触达", "实验组中首触后5日（11-08~11-12）无有效订单会员，11-13追加1条短信", "不追加APP推送"],
    ["数据质量", "已取消/全额退款订单不计有效；排除会员订单不混入实验统计", "核验表逐项闭合"]], [14, 62, 96])
wb.save(os.path.join(ATT, "附件01_召回任务书与增量评估口径.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "会员池台账", f"{ENTITY} · 沉睡会员池与分组台账（快照{SNAP_DATE.isoformat()}，{len(MEMBERS)}家）",
    ["会员ID","末次有效订单日","沉睡天数","历史累计GMV","历史累计订单数","沉睡层级","价值层级","纳入实验标记","排除原因","实验组别"],
    [[m["id"], m["last_date"], m["dorm"], float(m["hist_gmv"]), m["hist_orders"],
      m["dorm_code"], m["val_code"], "是" if m["included"] else "否",
      m["reason"] if m["reason"] else "—", m["group"]] for m in MEMBERS],
    [12,14,10,14,14,10,10,12,18,10],
    {2:"yyyy-mm-dd",3:INT,4:NUM2,5:INT},
    [f"沉睡天数=快照基准日{SNAP_DATE.isoformat()}-末次有效订单日；层级编码L1/L2/L3、价值编码V1/V2/V3对应附件01分层规则。",
     "纳入实验标记=是者进入实验/对照两组；=否者按排除原因不纳入，组别为未分组。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 会员池口径", ["字段", "说明"], [
    ["沉睡会员", f"快照基准日{SNAP_DATE.isoformat()}距末次有效订单≥{DORM_MIN}天"],
    ["历史累计GMV", "截至快照基准日会员全部有效订单实付合计，不含观察窗订单"],
    ["历史累计订单数", "截至快照基准日会员全部有效订单笔数"],
    ["实验组别", "实验组=短信+APP推送召回；对照组=不触达；未分组=排除会员"],
    ["分组方式", "9层（沉睡3×价值3）内随机1:1，排除规则适用于双方"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [22, 100])
wb.save(os.path.join(ATT, "附件02_沉睡会员池与分组台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "触达明细", f"{ENTITY} · 召回触达与成本台账（{N_TOUCHES}条触达）",
    ["触达ID","会员ID","波次","触达日期","渠道","触达内容","单价(元)","金额(元)"],
    [[t["id"], t["mid"], t["wave"], t["date"], t["channel"], t["content"], float(t["price"]), float(t["price"])] for t in TOUCHES],
    [12,12,10,12,10,64,10,10],
    {4:"yyyy-mm-dd",7:NUM2,8:NUM2},
    ["仅实验组会员产生触达记录；W1首轮为11-08短信+APP推送全员触达，W2追加为11-13对首触后5日无有效订单会员的短信。",
     "金额=单价；短信0.05元/条、APP推送0.01元/条。"])
sheet_table(wb, "成本与口径", f"{ENTITY} · 召回成本口径", ["成本项", "金额(元)", "口径"], [
    ["短信触达费", f2(SMS_COST), f"短信{SMS_N}条×0.05元/条"],
    ["APP推送触达费", f2(PUSH_COST), f"APP推送{PUSH_N}条×0.01元/条"],
    ["供应商平台服务费", f2(FIXED_A), "战役平台与数据服务固定费"],
    ["活动策划与创意费", f2(FIXED_B), "召回短信/推送文案与素材制作"],
    ["召回总成本", f2(TOTAL_COST), "短信费+推送费+固定成本合计；券让利已含于实付折让不重复计入"],
    ["沉睡召回券核销让利", f2(COUPON_TOTAL), f"实验组有效订单优惠金额合计{COUPON_ORDERS}笔；满99减25，已体现在实付与毛利中"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对", "—"]], [24, 14, 90])
wb.save(os.path.join(ATT, "附件03_召回触达与成本台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "窗口订单明细", f"{ENTITY} · 观察窗订单与复购台账（{N_ORDERS}笔）",
    ["订单ID","会员ID","下单时间","订单状态","实付金额","商品成本","毛利额","优惠金额","订单来源"],
    [[o["id"], o["mid"], o["dt"], o["status"], float(o["paid"]), float(o["cost"]), float(o["margin"]), float(o["coupon"]), o["source"]] for o in ORDERS],
    [12,12,18,12,12,12,12,12,14],
    {3:DTF,5:NUM2,6:NUM2,7:NUM2,8:NUM2},
    ["订单状态∈{已完成,已发货,运输中}为有效订单；已取消与全额退款不计入转化与GMV。",
     "优惠金额=实验组「沉睡召回券」核销让利（满99减25），对照组与排除会员为0；毛利额=实付金额-商品成本。",
     "本台账含池内全部会员（含排除会员）的观察窗订单；是否纳入实验统计须按附件02纳入实验标记关联判定。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 订单口径", ["字段", "说明"], [
    ["观察窗", f"{WIN_START.isoformat()}至{WIN_END.isoformat()}（14天，含首尾），附件已按窗口过滤"],
    ["有效订单", "订单状态为已完成/已发货/运输中；已取消、全额退款不计"],
    ["转化会员", "观察窗内≥1笔有效订单的纳入实验会员"],
    ["实付金额", "订单折后实收（含召回券让利折让）"],
    ["商品成本", "订单商品成本，不含履约与营销费"],
    ["毛利额", "实付金额-商品成本，保留2位小数"],
    ["优惠金额", "实验组召回券核销优惠；计入实付折让，不另计成本"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [18, 100])
wb.save(os.path.join(ATT, "附件04_观察窗订单与复购台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "分层矩阵", f"{ENTITY} · 分层复盘矩阵（9层）", ["沉睡层级","沉睡层级名称","价值层级","价值层级名称","沉睡天数范围","历史累计GMV范围(元)","复盘要求"],
    [[dc, DORMS[dc][0], vc, VALS[vc][0],
      f"{DORMS[dc][1]}~{DORMS[dc][2]}天" if dc != "L3" else f"≥{DORMS[dc][1]}天",
      f"{VALS[vc][1]:.2f}~{VALS[vc][2]:.2f}" if vc != "V1" else f"≥{VALS[vc][1]:.2f}",
      "输出人数/转化/率/GMV/毛利/增量并按增量人数分级"] for dc, vc in STRATA],
    [10,14,10,12,16,22,44])
sheet_table(wb, "分级标准", f"{ENTITY} · 分层复盘分级标准", ["复盘分级", "增量人数判定", "含义"], [
    ["高响应", "增量人数≥4", "该层召回增量显著，建议加大预算倾斜"],
    ["中响应", "2≤增量人数<4", "该层有正向增量，维持当前触达"],
    ["低响应", "0<增量人数<2", "增量微弱，复核券面与触达时点"],
    ["负向", "增量人数≤0", "增量为负或无增量，暂停该层并归因"]], [12, 18, 70])
sheet_table(wb, "核验清单", f"{ENTITY} · 数据质量核验清单", ["序号", "核验项", "闭合要求"], [
    ["Q1","会员池总数=纳入实验+排除","720=648+72"],
    ["Q2","排除原因五类合计","在途订单18+客诉18+活动命中9+状态异常18+通道不可用9=72"],
    ["Q3","实验/对照组人数","324+324=648；各层36+36"],
    ["Q4","订单总数拆分","总数=有效池内+池外（未分组）+噪声（取消/退款）"],
    ["Q5","有效订单=状态∈{已完成,已发货,运输中}","已取消与全额退款剔除"],
    ["Q6","池内有效订单按组拆分","实验组+对照组+未分组=有效订单总数"],
    ["Q7","会员口径GMV=订单口径GMV","两路径勾稽差=0"],
    ["Q8","分层增量合计=总增量","人数/GMV/毛利三项勾稽差=0"],
    ["Q9","触达条数=短信+推送","且金额=条数×单价"],
    ["Q10","成本勾稽","短信费+推送费+固定成本=召回总成本；券让利不重复计入"],
    ["Q11","增量公式同序","增量=实验组值-实验组人数×对照组值÷对照组人数"],
    ["Q12","百分比与金额精度","率6位小数、金额2位Decimal+ROUND_HALF_UP"]], [8, 40, 90])
sheet_table(wb, "ROI口径", f"{ENTITY} · ROI核算口径", ["项目", "口径", "说明"], [
    ["召回总成本", "短信费+APP推送费+供应商平台服务费+活动策划与创意费", "券让利已含于实付折让体现在毛利，不重复计入"],
    ["增量毛利", "实验组窗口毛利-实验组人数×对照组人均窗口毛利", "分母为召回总成本"],
    ["ROI", "增量毛利÷召回总成本", "≥1为回本"],
    ["净收益", "增量毛利-召回总成本", "正值为净赚"],
    ["增量GMV口径ROI", "增量GMV÷召回总成本", "参考口径，毛利口径为准"],
    ["分层ROI", "战役级核算；分层复盘按增量人数分级输出", "成本不跨层分摊，券让利已含毛利"]], [16, 66, 70])
wb.save(os.path.join(ATT, "附件05_分层复盘与核验矩阵.xlsx"))
print("attachments saved; MEMBERS=", len(MEMBERS), "ORDERS=", N_ORDERS, "TOUCHES=", N_TOUCHES,
      "T_CONV=", T_CONV_N, "C_CONV=", C_CONV_N, "WAVE2=", len(WAVE2))

# ---------- deliverable ----------
PN, ON, TN, DN = 723, N_ORDERS + 3, N_TOUCHES + 3, 651   # 快照/订单/触达/明细末行

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "评估结论总览"
ws.cell(1, 1, f"{ENTITY} · 沉睡会员召回战役增量评估报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "会员池快照基准日", SNAP_DATE, "yyyy-mm-dd"), (4, "首轮触达日", TOUCH_DATE, "yyyy-mm-dd"),
    (5, "追加触达日", WAVE2_DATE, "yyyy-mm-dd"), (6, "观察窗", f"{WIN_START.isoformat()}至{WIN_END.isoformat()}（14天，含首尾）", None),
    (7, "沉睡判定阈值", f"末次有效订单≥{DORM_MIN}天", None), (8, "分组方式", "9层内随机1:1；实验组短信+APP推送，对照组不触达", None),
    (9, "增量基线", "对照组自然复购率/人均GMV/人均毛利", None)]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["指标", "数值", "口径"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
KPI = [
    ("实验组人数", ("='实验组增量复算'!B4", N_T), "纳入实验有效会员", INT),
    ("对照组人数", ("='实验组增量复算'!C4", N_C), "纳入实验有效会员", INT),
    ("实验组转化人数", ("='实验组增量复算'!B6", T_CONV_N), "观察窗≥1笔有效订单", INT),
    ("对照组转化人数", ("='实验组增量复算'!C6", C_CONV_N), "自然复购基线", INT),
    ("实验组转化率", ("='实验组增量复算'!B7", T_RATE), "转化人数÷组内人数", PCT6),
    ("对照组转化率", ("='实验组增量复算'!C7", C_RATE), "自然复购率", PCT6),
    ("增量转化人数", ("='实验组增量复算'!D13", INC_PERSONS), "实验组-人数×对照组率", INT),
    ("增量GMV(元)", ("='实验组增量复算'!D14", INC_GMV), "实验组GMV-人数×对照组人均GMV", NUM2),
    ("增量毛利(元)", ("='实验组增量复算'!D15", INC_MARGIN), "实验组毛利-人数×对照组人均毛利", NUM2),
    ("增量转化率(百分点)", ("='实验组增量复算'!D16", INC_RATE), "实验组率-对照组率", PCT6),
    ("召回总成本(元)", ("='ROI核算'!B8", float(TOTAL_COST)), "短信+推送+固定成本", NUM2),
    ("ROI(增量毛利÷成本)", ("='ROI核算'!B21", ROI_MARGIN), "≥1为回本", ROI4),
    ("净收益(元)", ("='ROI核算'!B22", NET_MARGIN), "增量毛利-召回总成本", NUM2),
    ("增量人均GMV(元)", ("='实验组增量复算'!D17", None), "增量GMV÷增量人数", NUM2),
]
INC_AVG = INC_GMV / INC_PERSONS if INC_PERSONS else 0.0
for i, (name, (formula, expected), note, fmt) in enumerate(KPI):
    r = 13 + i
    put(ws, r, 1, name)
    put(ws, r, 2, (formula, expected if expected is not None else (INC_AVG if name.startswith("增量人均") else 0)), fmt=fmt)
    put(ws, r, 3, note)
autowidth(ws, [22, 16, 56]); wrap_all(ws, 1)

# ---------- 实验组增量复算 ----------
ws = wb.create_sheet("实验组增量复算")
ws.cell(1, 1, f"{ENTITY} · 实验组/对照组增量复算").font = TF; ws.merge_cells("A1:E1")
for j, h in enumerate(["指标", "实验组", "对照组", "增量/差值", "口径说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
DET = "'会员复购明细'"
rows_def = [
    ("组内会员数", f"=COUNTIFS({DET}!$B$4:$B${DN},\"实验组\")", f"=COUNTIFS({DET}!$B$4:$B${DN},\"对照组\")", "=B4-C4", "纳入实验有效会员（已剔除排除户）", INT, INT, INT, INT),
    ("窗口有效订单数", f"=SUMIFS({DET}!$E$4:$E${DN},{DET}!$B$4:$B${DN},\"实验组\")", f"=SUMIFS({DET}!$E$4:$E${DN},{DET}!$B$4:$B${DN},\"对照组\")", "=B5-C5", "观察窗内有效订单合计", INT, INT, INT, INT),
    ("转化会员数", f"=COUNTIFS({DET}!$B$4:$B${DN},\"实验组\",{DET}!$I$4:$I${DN},1)", f"=COUNTIFS({DET}!$B$4:$B${DN},\"对照组\",{DET}!$I$4:$I${DN},1)", "=B6-C6", "观察窗≥1笔有效订单", INT, INT, INT, INT),
    ("转化率", "=B6/B4", "=C6/C4", "=B7-C7", "转化人数÷组内人数", PCT6, PCT6, PCT6, None),
    ("窗口GMV(元)", f"=SUMIFS({DET}!$F$4:$F${DN},{DET}!$B$4:$B${DN},\"实验组\")", f"=SUMIFS({DET}!$F$4:$F${DN},{DET}!$B$4:$B${DN},\"对照组\")", "=B8-C8", "实付金额合计", NUM2, NUM2, NUM2, None),
    ("窗口毛利(元)", f"=SUMIFS({DET}!$G$4:$G${DN},{DET}!$B$4:$B${DN},\"实验组\")", f"=SUMIFS({DET}!$G$4:$G${DN},{DET}!$B$4:$B${DN},\"对照组\")", "=B9-C9", "实付-商品成本", NUM2, NUM2, NUM2, None),
    ("人均窗口GMV(元)", "=B8/B4", "=C8/C4", "=B10-C10", "GMV÷组内人数", NUM2, NUM2, NUM2, None),
    ("券核销金额(元)", f"=SUMIFS({DET}!$H$4:$H${DN},{DET}!$B$4:$B${DN},\"实验组\")", f"=SUMIFS({DET}!$H$4:$H${DN},{DET}!$B$4:$B${DN},\"对照组\")", "=B11-C11", "召回券核销优惠", NUM2, NUM2, NUM2, None),
    ("券核销订单数", f"=COUNTIFS('订单快照'!$J$4:$J${ON},\"实验组\",'订单快照'!$K$4:$K${ON},1,'订单快照'!$H$4:$H${ON},\">0\")",
                 f"=COUNTIFS('订单快照'!$J$4:$J${ON},\"对照组\",'订单快照'!$K$4:$K${ON},1,'订单快照'!$H$4:$H${ON},\">0\")", "=B12-C12", "优惠金额>0的有效订单", INT, INT, INT, None),
    ("增量转化人数", "", "", "=B6-B4*C6/C4", "实验组转化数-实验组人数×对照组转化率", None, None, None, INT),
    ("增量GMV(元)", "", "", "=B8-B4*C8/C4", "实验组GMV-实验组人数×对照组人均GMV", None, None, None, NUM2),
    ("增量毛利(元)", "", "", "=B9-B4*C9/C4", "实验组毛利-实验组人数×对照组人均毛利", None, None, None, NUM2),
    ("增量转化率(百分点)", "", "", "=B7-C7", "实验组率-对照组率", None, None, None, PCT6),
    ("增量人均GMV(元)", "", "", "=D14/MAX(D13,1)", "增量GMV÷增量人数", None, None, None, NUM2),
]
# 期望值表（与公式同序计算）
EXP_ROWS = [
    (N_T, N_C, N_T - N_C), (T_ST["orders"], C_ST["orders"], T_ST["orders"] - C_ST["orders"]),
    (T_CONV_N, C_CONV_N, T_CONV_N - C_CONV_N), (T_RATE, C_RATE, INC_RATE),
    (float(T_ST["gmv"]), float(C_ST["gmv"]), float(T_ST["gmv"]) - float(C_ST["gmv"])),
    (float(T_ST["margin"]), float(C_ST["margin"]), float(T_ST["margin"]) - float(C_ST["margin"])),
    (float(T_ST["gmv"]) / N_T, float(C_ST["gmv"]) / N_C, float(T_ST["gmv"]) / N_T - float(C_ST["gmv"]) / N_C),
    (float(T_ST["coupon"]), float(C_ST["coupon"]), float(T_ST["coupon"]) - float(C_ST["coupon"])),
    (COUPON_ORDERS, 0, COUPON_ORDERS),
    (None, None, INC_PERSONS), (None, None, INC_GMV), (None, None, INC_MARGIN),
    (None, None, INC_RATE), (None, None, INC_AVG),
]
for i, (name, fb, fc, fd, note, fB, fC, fD, fE) in enumerate(rows_def):
    r = 4 + i
    ex = EXP_ROWS[i]
    put(ws, r, 1, name)
    if fb:
        put(ws, r, 2, (fb, ex[0]), fmt=fB)
        put(ws, r, 3, (fc, ex[1]), fmt=fC)
        put(ws, r, 4, (fd, ex[2]), fmt=fD)
    else:
        put(ws, r, 4, (fd, ex[2]), fmt=fD)
    put(ws, r, 5, note)
autowidth(ws, [18, 16, 16, 16, 56]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 分层复盘 ----------
ws = wb.create_sheet("分层复盘")
ws.cell(1, 1, f"{ENTITY} · 9层分层复盘（沉睡层级×价值层级）").font = TF; ws.merge_cells("A1:W1")
sh = ["沉睡层级","沉睡层级名称","价值层级","价值层级名称",
      "实验组人数","实验组转化","实验组转化率","实验组GMV","实验组毛利","实验组人均GMV","实验组券核销",
      "对照组人数","对照组转化","对照组转化率","对照组GMV","对照组毛利","对照组人均GMV","对照组券核销",
      "增量人数","增量GMV","增量毛利","增量转化率","复盘分级"]
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
DETQ = f"{DET}!$C$4:$C${DN}"; DETV = f"{DET}!$D$4:$D${DN}"; DETG = f"{DET}!$B$4:$B${DN}"
for i, (dc, vc) in enumerate(STRATA):
    r = 4 + i
    s = STRAT_STATS[(dc, vc)]
    t, c = s["t"], s["c"]
    base = dict(dc=dc, vc=vc)
    def cnt(grp, conv=False):
        crit = f'{DETQ},"{dc}",{DETV},"{vc}",{DETG},"{grp}"' + (f',{DET}!$I$4:$I${DN},1' if conv else "")
        return f"=COUNTIFS({crit})"
    def sm(col, grp):
        return f"=SUMIFS({DET}!${col}$4:${col}${DN},{DETQ},\"{dc}\",{DETV},\"{vc}\",{DETG},\"{grp}\")"
    vals = [
        dc, DORMS[dc][0], vc, VALS[vc][0],
        (cnt("实验组"), t["n"]), (cnt("实验组", True), t["conv"]),
        (f"=F{r}/E{r}", t["conv"] / t["n"] if t["n"] else 0),
        (sm("F", "实验组"), float(t["gmv"])), (sm("G", "实验组"), float(t["margin"])),
        (f"=H{r}/E{r}", float(t["gmv"]) / t["n"] if t["n"] else 0),
        (sm("H", "实验组"), float(t["coupon"])),
        (cnt("对照组"), c["n"]), (cnt("对照组", True), c["conv"]),
        (f"=M{r}/L{r}", c["conv"] / c["n"] if c["n"] else 0),
        (sm("F", "对照组"), float(c["gmv"])), (sm("G", "对照组"), float(c["margin"])),
        (f"=O{r}/L{r}", float(c["gmv"]) / c["n"] if c["n"] else 0),
        (sm("H", "对照组"), float(c["coupon"])),
        (f"=F{r}-E{r}*M{r}/L{r}", s["inc_persons"]),
        (f"=H{r}-E{r}*O{r}/L{r}", s["inc_gmv"]),
        (f"=I{r}-E{r}*P{r}/L{r}", s["inc_margin"]),
        (f"=G{r}-N{r}", s["inc_rate"]),
        (f'=IF(S{r}>=4,"高响应",IF(S{r}>=2,"中响应",IF(S{r}>0,"低响应","负向")))',
         "高响应" if s["inc_persons"] >= 4 else ("中响应" if s["inc_persons"] >= 2 else ("低响应" if s["inc_persons"] > 0 else "负向"))),
    ]
    fmts = {5:INT,6:INT,7:PCT6,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:INT,13:INT,14:PCT6,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:INT,20:NUM2,21:NUM2,22:PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v if not isinstance(v, tuple) else v, fmt=fmts.get(j))
# 合计行
STRAT_SUMS = {
    "t_n": sum(s["t"]["n"] for s in STRAT_STATS.values()), "t_conv": sum(s["t"]["conv"] for s in STRAT_STATS.values()),
    "t_gmv": float(sum((s["t"]["gmv"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "t_margin": float(sum((s["t"]["margin"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "t_coupon": float(sum((s["t"]["coupon"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "c_n": sum(s["c"]["n"] for s in STRAT_STATS.values()), "c_conv": sum(s["c"]["conv"] for s in STRAT_STATS.values()),
    "c_gmv": float(sum((s["c"]["gmv"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "c_margin": float(sum((s["c"]["margin"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "c_coupon": float(sum((s["c"]["coupon"] for s in STRAT_STATS.values()), Decimal("0.00"))),
    "inc_persons": sum(s["inc_persons"] for s in STRAT_STATS.values()),
    "inc_gmv": sum(s["inc_gmv"] for s in STRAT_STATS.values()),
    "inc_margin": sum(s["inc_margin"] for s in STRAT_STATS.values()),
}
put(ws, 14, 1, "合计", bold=True); ws.merge_cells("A14:D14")
for col, key in [(5,"t_n"),(6,"t_conv"),(8,"t_gmv"),(9,"t_margin"),(11,"t_coupon"),
                 (12,"c_n"),(13,"c_conv"),(15,"c_gmv"),(16,"c_margin"),(18,"c_coupon"),
                 (19,"inc_persons"),(20,"inc_gmv"),(21,"inc_margin")]:
    put(ws, 14, col, (f"=SUM({get_column_letter(col)}4:{get_column_letter(col)}12)", STRAT_SUMS[key]),
        fmt=INT if key in ("t_n","t_conv","c_n","c_conv","inc_persons") else NUM2, bold=True)
autowidth(ws, [10,14,10,12,10,10,10,12,12,12,12,10,10,10,12,12,12,12,10,12,12,10,10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- ROI核算 ----------
ws = wb.create_sheet("ROI核算")
ws.cell(1, 1, f"{ENTITY} · 召回成本与ROI核算").font = TF; ws.merge_cells("A1:D1")
for j, h in enumerate(["项目", "金额/数值", "口径说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
ROI_ROWS = [
    ("短信触达费(元)", (f"=SUMIFS('触达快照'!$H$4:$H${TN},'触达快照'!$E$4:$E${TN},\"短信\")", float(SMS_COST)), f"短信{SMS_N}条×0.05元/条", NUM2),
    ("APP推送触达费(元)", (f"=SUMIFS('触达快照'!$H$4:$H${TN},'触达快照'!$E$4:$E${TN},\"APP推送\")", float(PUSH_COST)), f"APP推送{PUSH_N}条×0.01元/条", NUM2),
    ("供应商平台服务费(元)", (FIXED_A, float(FIXED_A)), "战役平台与数据服务固定费", NUM2),
    ("活动策划与创意费(元)", (FIXED_B, float(FIXED_B)), "召回文案与素材制作", NUM2),
    ("召回总成本(元)", ("=B4+B5+B6+B7", float(TOTAL_COST)), "短信费+推送费+固定成本；券让利已含毛利不重复计入", NUM2),
]
for i, (name, ref, note, fmt) in enumerate(ROI_ROWS):
    r = 4 + i
    put(ws, r, 1, name)
    if isinstance(ref, tuple) and isinstance(ref[0], str) and ref[0].startswith("="):
        put(ws, r, 2, ref, fmt=fmt)
    else:
        put(ws, r, 2, float(ref[0]), fmt=fmt)
    put(ws, r, 3, note); ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
put(ws, 10, 1, "券核销让利合计(元·备查)", bold=True)
put(ws, 10, 2, (f"=SUMIFS('订单快照'!$H$4:$H${ON},'订单快照'!$J$4:$J${ON},\"实验组\",'订单快照'!$K$4:$K${ON},1)", float(COUPON_TOTAL)), fmt=NUM2)
put(ws, 10, 3, f"实验组有效订单优惠金额合计{COUPON_ORDERS}笔；满99减25，已体现在实付折让与毛利中，不重复计入成本"); ws.merge_cells("C10:D10")
put(ws, 11, 1, "券核销订单数", bold=True)
put(ws, 11, 2, (f"=COUNTIFS('订单快照'!$J$4:$J${ON},\"实验组\",'订单快照'!$K$4:$K${ON},1,'订单快照'!$H$4:$H${ON},\">0\")", COUPON_ORDERS), fmt=INT)
put(ws, 11, 3, "优惠金额>0的实验组有效订单数"); ws.merge_cells("C11:D11")
RET_ROWS = [
    ("实验组窗口GMV(元)", ("='实验组增量复算'!B8", float(T_ST["gmv"])), "实付合计", NUM2),
    ("对照组窗口GMV(元)", ("='实验组增量复算'!C8", float(C_ST["gmv"])), "自然复购基线", NUM2),
    ("增量GMV(元)", ("='实验组增量复算'!D14", INC_GMV), "人数×对照组人均口径", NUM2),
    ("实验组窗口毛利(元)", ("='实验组增量复算'!B9", float(T_ST["margin"])), "实付-成本", NUM2),
    ("对照组窗口毛利(元)", ("='实验组增量复算'!C9", float(C_ST["margin"])), "自然复购基线", NUM2),
    ("增量毛利(元)", ("='实验组增量复算'!D15", INC_MARGIN), "分子口径", NUM2),
    ("增量转化人数", ("='实验组增量复算'!D13", INC_PERSONS), "人", INT),
    ("触达总条数", (f"=COUNTA('触达快照'!$A$4:$A${TN})", N_TOUCHES), "短信+APP推送", INT),
    ("ROI(增量毛利÷总成本)", ("=B18/B8", ROI_MARGIN), "≥1为回本", ROI4),
    ("净收益(元)", ("=B18-B8", NET_MARGIN), "增量毛利-召回总成本", NUM2),
    ("ROI(增量GMV÷总成本)", ("=B15/B8", ROI_GMV), "参考口径，毛利口径为准", ROI4),
    ("回本判定", ('=IF(B21>=1,"已回本","未回本")', "已回本" if ROI_MARGIN >= 1 else "未回本"), "ROI≥1", None),
]
for i, (name, ref, note, fmt) in enumerate(RET_ROWS):
    r = 13 + i
    put(ws, r, 1, name)
    put(ws, r, 2, ref, fmt=fmt)
    put(ws, r, 3, note); ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
autowidth(ws, [26, 16, 80]); wrap_all(ws, 1)

# ---------- 数据质量与口径核验 ----------
ws = wb.create_sheet("数据质量与口径核验")
ws.cell(1, 1, f"{ENTITY} · 数据质量与口径核验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
# CHK条目：(校验项, B值, C值, 说明)；B/C为put()值——公式给(formula,expected)元组，字面量给原值
def _f(f, e): return (f, e)
CHK = [
    ("会员池总数", _f(f"=COUNTA('会员池快照'!$A$4:$A${PN})", 720), 720, "快照720家"),
    ("纳入实验会员", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"是\")", 648), 648, "是=纳入"),
    ("排除会员", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\")", 72), 72, "否=排除"),
    ("排除-在途订单", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\",'会员池快照'!$I$4:$I${PN},\"在途订单未完成\")", 18), 18, "E1"),
    ("排除-客诉处理中", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\",'会员池快照'!$I$4:$I${PN},\"客诉处理中\")", 18), 18, "E2"),
    ("排除-同期活动命中", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\",'会员池快照'!$I$4:$I${PN},\"同期活动命中\")", 9), 9, "E3"),
    ("排除-会员状态异常", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\",'会员池快照'!$I$4:$I${PN},\"会员状态异常\")", 18), 18, "E4"),
    ("排除-触达通道不可用", _f(f"=COUNTIFS('会员池快照'!$H$4:$H${PN},\"否\",'会员池快照'!$I$4:$I${PN},\"触达通道不可用\")", 9), 9, "E5"),
    ("实验组人数", _f(f"=COUNTIFS({DET}!$B$4:$B${DN},\"实验组\")", N_T), N_T, "明细表"),
    ("对照组人数", _f(f"=COUNTIFS({DET}!$B$4:$B${DN},\"对照组\")", N_C), N_C, "明细表"),
    ("实验组各层=36", _f("=COUNTIF('分层复盘'!$E$4:$E$12,36)", 9), 9, "9层各36人"),
    ("对照组各层=36", _f("=COUNTIF('分层复盘'!$L$4:$L$12,36)", 9), 9, "9层各36人"),
    ("订单总数", _f(f"=COUNTA('订单快照'!$A$4:$A${ON})", N_ORDERS), N_ORDERS, "含噪声"),
    ("有效订单数", _f(f"=SUM('订单快照'!$K$4:$K${ON})", ORD_VALID_N), ORD_VALID_N, "K=1有效"),
    ("池内有效订单", _f(f"=SUMIFS('订单快照'!$K$4:$K${ON},'订单快照'!$J$4:$J${ON},\"实验组\")+SUMIFS('订单快照'!$K$4:$K${ON},'订单快照'!$J$4:$J${ON},\"对照组\")", ORD_BY_GROUP["实验组"] + ORD_BY_GROUP["对照组"]), ORD_BY_GROUP["实验组"] + ORD_BY_GROUP["对照组"], "实验+对照"),
    ("池外有效订单", _f(f"=SUMIFS('订单快照'!$K$4:$K${ON},'订单快照'!$J$4:$J${ON},\"未分组\")", ORD_BY_GROUP["未分组"]), ORD_BY_GROUP["未分组"], "排除会员自然复购"),
    ("噪声订单", _f(f"=COUNTA('订单快照'!$A$4:$A${ON})-SUM('订单快照'!$K$4:$K${ON})", ORD_NOISE_N), ORD_NOISE_N, "取消+全额退款"),
    ("触达总条数", _f(f"=COUNTA('触达快照'!$A$4:$A${TN})", N_TOUCHES), N_TOUCHES, "W1+W2"),
    ("短信条数", _f(f"=COUNTIFS('触达快照'!$E$4:$E${TN},\"短信\")", SMS_N), SMS_N, "首轮+追加"),
    ("APP推送条数", _f(f"=COUNTIFS('触达快照'!$E$4:$E${TN},\"APP推送\")", PUSH_N), PUSH_N, "仅首轮"),
    ("触达金额勾稽", _f(f"=SUM('触达快照'!$H$4:$H${TN})", float(SMS_COST + PUSH_COST)), round(float(SMS_COST + PUSH_COST), 2), "条数×单价"),
    ("实验组GMV勾稽", _f(f"=SUMIFS({DET}!$F$4:$F${DN},{DET}!$B$4:$B${DN},\"实验组\")", float(T_ST["gmv"])),
     _f(f"=SUMIFS('订单快照'!$E$4:$E${ON},'订单快照'!$J$4:$J${ON},\"实验组\",'订单快照'!$K$4:$K${ON},1)", ORDER_GMV_CHECK["实验组"]), "明细=订单快照两路径"),
    ("对照组GMV勾稽", _f(f"=SUMIFS({DET}!$F$4:$F${DN},{DET}!$B$4:$B${DN},\"对照组\")", float(C_ST["gmv"])),
     _f(f"=SUMIFS('订单快照'!$E$4:$E${ON},'订单快照'!$J$4:$J${ON},\"对照组\",'订单快照'!$K$4:$K${ON},1)", ORDER_GMV_CHECK["对照组"]), "明细=订单快照两路径"),
    ("分层增量人数合计", _f("=SUM('分层复盘'!$S$4:$S$12)", INC_PERSONS), round(INC_PERSONS, 2), "vs增量复算D13"),
    ("分层增量GMV合计", _f("=SUM('分层复盘'!$T$4:$T$12)", INC_GMV), round(INC_GMV, 2), "vs增量复算D14"),
    ("分层增量毛利合计", _f("=SUM('分层复盘'!$U$4:$U$12)", INC_MARGIN), round(INC_MARGIN, 2), "vs增量复算D15"),
    ("订单金额桥接", _f(f"=ROUND(SUM('订单快照'!$E$4:$E${ON})-SUM('订单快照'!$F$4:$F${ON})-SUM('订单快照'!$G$4:$G${ON}),2)", 0.0), 0.0, "实付-成本=毛利"),
    ("优惠仅限实验组", _f(f"=SUMIFS('订单快照'!$H$4:$H${ON},'订单快照'!$J$4:$J${ON},\"对照组\")+SUMIFS('订单快照'!$H$4:$H${ON},'订单快照'!$J$4:$J${ON},\"未分组\")", 0.0), 0.0, "对照/未分组优惠=0"),
]
def _chk_is_float(v):
    if isinstance(v, tuple): v = v[1]
    return isinstance(v, float)
for i, (name, bv, cv, note) in enumerate(CHK):
    r = 4 + i
    fmt = NUM2 if (_chk_is_float(bv) or _chk_is_float(cv)) else INT
    put(ws, r, 1, name)
    put(ws, r, 2, bv, fmt=fmt)
    put(ws, r, 3, cv, fmt=fmt)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},2)", 0.0), fmt=NUM2)
    put(ws, r, 5, (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过"))
    put(ws, r, 6, note)
autowidth(ws, [22, 16, 16, 10, 10, 44]); wrap_all(ws, 1)

# ---------- 会员复购明细（648行，公式） ----------
ws = wb.create_sheet("会员复购明细")
ws.cell(1, 1, f"{ENTITY} · 纳入实验会员复购明细（{len(VALID_MEMBERS)}家）").font = TF; ws.merge_cells("A1:I1")
for j, h in enumerate(["会员ID","实验组别","沉睡层级","价值层级","窗口有效订单数","窗口GMV","窗口毛利","窗口优惠金额","转化标记"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ORD_B = f"'订单快照'!$B$4:$B${ON}"; ORD_K = f"'订单快照'!$K$4:$K${ON}"
for i, m in enumerate(VALID_MEMBERS):
    r = 4 + i
    st = MSTATS[m["id"]]
    vals = [
        m["id"],
        (f"=IFERROR(VLOOKUP($A{r},'会员池快照'!$A$4:$J${PN},10,FALSE),\"\")", m["group"]),
        (f"=IFERROR(VLOOKUP($A{r},'会员池快照'!$A$4:$J${PN},6,FALSE),\"\")", m["dorm_code"]),
        (f"=IFERROR(VLOOKUP($A{r},'会员池快照'!$A$4:$J${PN},7,FALSE),\"\")", m["val_code"]),
        (f"=COUNTIFS({ORD_B},$A{r},{ORD_K},1)", st["orders"]),
        (f"=SUMIFS('订单快照'!$E$4:$E${ON},{ORD_B},$A{r},{ORD_K},1)", float(st["gmv"])),
        (f"=SUMIFS('订单快照'!$G$4:$G${ON},{ORD_B},$A{r},{ORD_K},1)", float(st["margin"])),
        (f"=SUMIFS('订单快照'!$H$4:$H${ON},{ORD_B},$A{r},{ORD_K},1)", float(st["coupon"])),
        (f"=IF(E{r}>0,1,0)", 1 if m["converted"] else 0),
    ]
    fmts = {5:INT, 6:NUM2, 7:NUM2, 8:NUM2, 9:INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [12,10,10,10,12,12,12,14,10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 会员池快照（720行，值） ----------
ws = wb.create_sheet("会员池快照")
ws.cell(1, 1, f"{ENTITY} · 会员池快照（附件02只读镜像+组别列）").font = TF; ws.merge_cells("A1:J1")
for j, h in enumerate(["会员ID","末次有效订单日","沉睡天数","历史累计GMV","历史累计订单数","沉睡层级","价值层级","纳入实验标记","排除原因","实验组别"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, m in enumerate(MEMBERS):
    r = 4 + i
    vals = [m["id"], m["last_date"], m["dorm"], float(m["hist_gmv"]), m["hist_orders"],
            m["dorm_code"], m["val_code"], "是" if m["included"] else "否",
            m["reason"] if m["reason"] else "—", m["group"]]
    fmts = {2:"yyyy-mm-dd", 3:INT, 4:NUM2, 5:INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [12,14,10,14,14,10,10,12,18,10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 订单快照（值+J组别/K有效公式） ----------
ws = wb.create_sheet("订单快照")
ws.cell(1, 1, f"{ENTITY} · 观察窗订单快照（附件04镜像+组别/有效派生列）").font = TF; ws.merge_cells("A1:K1")
for j, h in enumerate(["订单ID","会员ID","下单时间","订单状态","实付金额","商品成本","毛利额","优惠金额","订单来源","会员组别","有效订单标记"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, o in enumerate(ORDERS):
    r = 4 + i
    vals = [o["id"], o["mid"], o["dt"], o["status"], float(o["paid"]), float(o["cost"]),
            float(o["margin"]), float(o["coupon"]), o["source"],
            (f"=IFERROR(VLOOKUP(B{r},'会员池快照'!$A$4:$J${PN},10,FALSE),\"\")", MID2GROUP[o["mid"]]),
            (f'=IF(OR(D{r}="已取消",D{r}="全额退款"),0,1)', 1 if o["valid"] else 0)]
    fmts = {3:DTF, 5:NUM2, 6:NUM2, 7:NUM2, 8:NUM2}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [12,12,18,12,12,12,12,12,14,10,12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 触达快照（值） ----------
ws = wb.create_sheet("触达快照")
ws.cell(1, 1, f"{ENTITY} · 触达快照（附件03只读镜像）").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["触达ID","会员ID","波次","触达日期","渠道","触达内容","单价(元)","金额(元)"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, t in enumerate(TOUCHES):
    r = 4 + i
    vals = [t["id"], t["mid"], t["wave"], t["date"], t["channel"], t["content"], float(t["price"]), float(t["price"])]
    fmts = {4:"yyyy-mm-dd", 7:NUM2, 8:NUM2}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [12,12,10,12,10,64,10,10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 口径说明 ----------
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 口径说明与数据底表索引").font = TF; ws.merge_cells("A1:C1")
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("增量口径", "增量=实验组值-实验组人数×对照组值÷对照组人数；对照组为不触达自然复购基线"),
    ("分组", "9层（沉睡L1/L2/L3×价值V1/V2/V3）内随机1:1；排除规则适用于双方"),
    ("排除", "在途订单/客诉处理中/同期活动命中/会员状态异常/触达通道不可用共72家不纳入"),
    ("有效订单", "状态∈{已完成,已发货,运输中}；已取消与全额退款不计"),
    ("观察窗", f"{WIN_START.isoformat()}至{WIN_END.isoformat()}（14天含首尾）；触达日{TOUCH_DATE.isoformat()}、追加日{WAVE2_DATE.isoformat()}"),
    ("成本", "召回总成本=短信费+推送费+供应商平台服务费1200+策划创意费800；券让利已含实付折让体现在毛利，不重复计入"),
    ("精度", "金额Decimal+ROUND_HALF_UP保留2位；率与增量6位小数（0.000000%）"),
    ("数据底表", "会员池快照=附件02镜像；订单快照=附件04镜像+组别/有效派生列；触达快照=附件03镜像；会员复购明细=648家纳入会员的窗口订单聚合"),
    ("平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"),
]
for i, (a, b) in enumerate(notes):
    put(ws, 4 + i, 1, a, bold=True); put(ws, 4 + i, 2, b)
autowidth(ws, [22, 110]); wrap_all(ws, 1)

# ---------- 公式语义独立验算 + OOXML缓存 + 落盘 ----------
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
name = "沉睡会员召回增量评估报告.xlsx"
path = os.path.join(DEL, name)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# 语义复算：增量=实验组-人数×对照组/对照组人数
det = wv["会员复购明细"]
t_conv = sum(1 for r in range(4, DN) if det.cell(r, 2).value == "实验组" and det.cell(r, 9).value == 1)
c_conv = sum(1 for r in range(4, DN) if det.cell(r, 2).value == "对照组" and det.cell(r, 9).value == 1)
assert (t_conv, c_conv) == (T_CONV_N, C_CONV_N)
assert all(wv["数据质量与口径核验"].cell(r, 5).value == "通过" for r in range(4, 4 + len(CHK)))
# XML cache presence
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
strat_rows = []
for dc, vc in STRATA:
    s = STRAT_STATS[(dc, vc)]
    strat_rows.append(dict(dorm=dc, dorm_name=DORMS[dc][0], val=vc, val_name=VALS[vc][0],
        t_n=s["t"]["n"], t_conv=s["t"]["conv"], c_n=s["c"]["n"], c_conv=s["c"]["conv"],
        t_gmv=float(s["t"]["gmv"]), c_gmv=float(s["c"]["gmv"]),
        t_margin=float(s["t"]["margin"]), c_margin=float(s["c"]["margin"]),
        inc_persons=s["inc_persons"], inc_gmv=s["inc_gmv"], inc_margin=s["inc_margin"], inc_rate=s["inc_rate"]))
GRADE_CNT = Counter(("高响应" if s["inc_persons"] >= 4 else ("中响应" if s["inc_persons"] >= 2 else ("低响应" if s["inc_persons"] > 0 else "负向"))) for s in STRAT_STATS.values())
TODAY = date.today().isoformat()
stats_core = {
 "member_pool_total": len(MEMBERS), "included_members": len(VALID_MEMBERS), "excluded_members": len(MEMBERS) - len(VALID_MEMBERS),
 "treatment_members": N_T, "control_members": N_C,
 "treatment_conversions": T_CONV_N, "control_conversions": C_CONV_N,
 "treatment_rate": T_RATE, "control_rate": C_RATE, "uplift_rate": INC_RATE,
 "incremental_persons": INC_PERSONS, "incremental_gmv": INC_GMV, "incremental_margin": INC_MARGIN,
 "incremental_avg_gmv": INC_AVG,
 "treatment_orders": T_ST["orders"], "control_orders": C_ST["orders"],
 "treatment_gmv": float(T_ST["gmv"]), "control_gmv": float(C_ST["gmv"]),
 "treatment_margin": float(T_ST["margin"]), "control_margin": float(C_ST["margin"]),
 "treatment_coupon": float(T_ST["coupon"]),
 "order_total": N_ORDERS, "order_valid": ORD_VALID_N, "order_noise": ORD_NOISE_N,
 "order_paid_total": float(ORD_PAID), "order_cost_total": float(ORD_COST), "order_margin_total": float(ORD_MARGIN),
 "order_by_group": ORD_BY_GROUP,
 "touch_total": N_TOUCHES, "sms_touches": SMS_N, "push_touches": PUSH_N, "wave2_touches": len(WAVE2),
 "sms_cost": float(SMS_COST), "push_cost": float(PUSH_COST), "fixed_cost": float(FIXED_COST),
 "total_cost": float(TOTAL_COST), "coupon_total": float(COUPON_TOTAL), "coupon_orders": COUPON_ORDERS,
 "roi_margin": ROI_MARGIN, "net_margin": NET_MARGIN, "roi_gmv": ROI_GMV,
 "strata": strat_rows, "strata_grade_counts": dict(GRADE_CNT),
 "exclusion_reason_counts": dict(EXCL_CNT),
}
skill_desc = "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。"
roles = "CRM数据分析师、增长分析师、私域运营、绩效分析专员、会员运营"
ability = "评估召回活动增量效果 ||| 构建增量评估口径 ||| 分层复盘与ROI核算 ||| 数据质量与口径核验 [3/6]"
qualification = "8年CRM数据分析与增长分析经验，主导过会员生命周期运营与A/B实验增量评估；熟悉实验组/对照组增量口径、分层复盘、ROI核算（触达成本、券让利、固定成本分摊）、沉睡会员召回与双11大促节奏；能够把会员级台账与订单长表转化为可审计、可复算、可执行的召回增量评估报告。"

prompt = f"""你是{ENTITY}会员运营部CRM数据分析师。2026-11-08双11启动日，品牌对沉睡会员执行了「短信+APP推送」全渠道召回战役（首轮全员触达+第5日对未转化会员追加短信），观察窗为2026-11-08至2026-11-21共14天。请对本次战役做增量评估，输出《沉睡会员召回增量评估报告.xlsx》，供战役复盘、预算分配与下轮召回策略迭代使用。

现提供：附件01召回任务书与增量评估口径（有效订单/观察窗/转化/增量/ROI口径、分层与排除规则、触达与成本单价）；附件02沉睡会员池与分组台账（{len(MEMBERS)}家快照会员，含沉睡层级、价值层级、纳入标记、排除原因、实验组别）；附件03召回触达与成本台账（{N_TOUCHES}条触达明细与成本口径）；附件04观察窗订单与复购台账（{N_ORDERS}笔订单，含状态、实付、成本、毛利、优惠金额、订单来源）；附件05分层复盘与核验矩阵（9层定义、复盘分级标准、核验清单、ROI口径）。

请完成：①按附件01口径构建增量评估口径：有效订单=状态∈{{已完成,已发货,运输中}}，观察窗=11-08~11-21，转化=窗口内≥1笔有效订单，排除72家不纳入实验；②实验组（{N_T}人）与对照组（{N_C}人）分别核算转化人数、转化率、窗口GMV、窗口毛利、券核销，计算增量人数/增量GMV/增量毛利/增量转化率（增量=实验组值-实验组人数×对照组值÷对照组人数）；③按沉睡层级×价值层级9层分层复盘，每层输出两组人数、转化、率、GMV、毛利、人均与增量，按增量人数分级（≥4高响应/2~3中响应/1低响应/≤0负向）；④核算召回总成本（短信{SMS_N}条×0.05+推送{PUSH_N}条×0.01+固定2000.00元）与ROI（增量毛利÷总成本）及净收益，券让利已含于实付折让体现在毛利、不重复计入；⑤完成会员池、分组、订单拆分、分层增量、触达成本与金额勾稽核验，所有勾稽差为0。

注意：增量评估只度量战役对沉睡会员的增量复购，不评价全量会员经营；对照组未触达，其复购为自然基线。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；{len(VALID_MEMBERS)}家纳入会员、{N_ORDERS}笔订单、{N_TOUCHES}条触达的全部数字须可由附件01~05独立复算。"""

golden = f"""《沉睡会员召回增量评估报告》目标结论
（{ENTITY} · 沉睡会员召回战役 · 首轮触达2026-11-08 · 观察窗2026-11-08~2026-11-21）

一、总体结论
会员池快照{len(MEMBERS)}家，按排除规则剔除{len(MEMBERS)-len(VALID_MEMBERS)}家后纳入实验{len(VALID_MEMBERS)}家：实验组{N_T}人、对照组{N_C}人，9层（沉睡L1/L2/L3×价值V1/V2/V3）内各36+36人。观察窗内实验组转化{T_CONV_N}人（转化率{pct6(T_RATE)}），对照组转化{C_CONV_N}人（{pct6(C_RATE)}），增量转化率{pct6(INC_RATE)}。增量人数{INC_PERSONS:.0f}人、增量GMV {INC_GMV:,.2f}元、增量毛利{INC_MARGIN:,.2f}元、增量人均GMV {INC_AVG:,.2f}元。

二、成本与ROI
召回总成本{float(TOTAL_COST):,.2f}元=短信{SMS_N}条×0.05元（{float(SMS_COST):,.2f}元）+APP推送{PUSH_N}条×0.01元（{float(PUSH_COST):,.2f}元）+固定成本2000.00元（供应商平台服务费1200.00+策划创意费800.00）。实验组券核销{COUPON_ORDERS}笔、让利{float(COUPON_TOTAL):,.2f}元，已含于实付折让体现在毛利、不重复计入成本。ROI（增量毛利÷总成本）={ROI_MARGIN:.4f}，净收益{NET_MARGIN:,.2f}元，增量GMV口径ROI={ROI_GMV:.4f}，判定已回本。

三、分层复盘
9层全部为正增量：高响应4层（L1V1增量{STRAT_STATS[('L1','V1')]['inc_persons']:.0f}人、L1V2 {STRAT_STATS[('L1','V2')]['inc_persons']:.0f}人、L1V3 {STRAT_STATS[('L1','V3')]['inc_persons']:.0f}人、L2V1 {STRAT_STATS[('L2','V1')]['inc_persons']:.0f}人）、中响应4层（L2V2 {STRAT_STATS[('L2','V2')]['inc_persons']:.0f}人、L2V3 {STRAT_STATS[('L2','V3')]['inc_persons']:.0f}人、L3V1 {STRAT_STATS[('L3','V1')]['inc_persons']:.0f}人、L3V2 {STRAT_STATS[('L3','V2')]['inc_persons']:.0f}人）、低响应1层（L3V3增量{STRAT_STATS[('L3','V3')]['inc_persons']:.0f}人）。沉睡越深增量越小，轻度沉睡层召回效率最高；高价值层增量GMV贡献最大。

四、数据质量核验
会员池720=纳入648+排除72；排除五类18+18+9+18+9=72；实验324+对照324=648且各层36+36；订单{N_ORDERS}笔=有效{ORD_VALID_N}+噪声{ORD_NOISE_N}，有效订单按组拆分实验{ORD_BY_GROUP['实验组']}+对照{ORD_BY_GROUP['对照组']}+未分组{ORD_BY_GROUP['未分组']}={ORD_VALID_N}；触达{N_TOUCHES}条=短信{SMS_N}+推送{PUSH_N}；会员口径与订单口径GMV勾稽差0，分层增量合计=总增量，所有勾稽差为0。

五、交付要求
交付物须保留648家会员复购明细、9层分层指标、成本构成、ROI与全部核验闭合；所有数字可由附件01~05独立复算。"""

steps = [
    "锁定口径：以附件01为准，快照基准日2026-11-01、观察窗2026-11-08~2026-11-21、有效订单=状态∈{已完成,已发货,运输中}、排除五类规则、增量=实验组值-实验组人数×对照组值÷对照组人数、ROI=增量毛利÷召回总成本。",
    "构建实验总体：按附件02剔除72家排除会员（在途订单/客诉/活动命中/状态异常/通道不可用），确认实验组324人与对照组324人、9层各36+36人的分组闭合。",
    "复算转化与GMV：关联附件04订单台账，按会员ID聚合窗口有效订单数、GMV、毛利、券核销，得出两组转化人数、转化率、GMV、毛利与人均指标。",
    "计算增量：按增量公式逐指标计算增量人数、增量GMV、增量毛利、增量转化率；核对分层增量合计与总增量一致。",
    "分层复盘：按沉睡层级×价值层级9层输出两组指标与增量，按增量人数≥4/2~3/1/≤0分级，归纳沉睡深度与价值层级对召回效率的影响。",
    "核算ROI与闭合：汇总短信{SMS_N}条、推送{PUSH_N}条触达成本与固定成本2000.00元，计算ROI与净收益；完成会员池、分组、订单拆分、分层增量、触达成本与金额勾稽，全部差异为0。".format(SMS_N=SMS_N, PUSH_N=PUSH_N),
]

rubrics = [
    ["增量评估口径构建完整且正确","须按附件01口径执行：有效订单=状态∈{已完成,已发货,运输中}、观察窗2026-11-08~2026-11-21、转化=窗口内≥1笔有效订单、排除72家不纳入；不得把已取消/全额退款或排除会员订单计入","增量评估的可信度取决于口径一致性，口径错则全盘皆错","附件01增量评估口径、附件04订单台账、交付物会员复购明细/实验组增量复算","纳入648家、有效订单判定、观察窗14天；口径偏差即判失败","允许用文字声明口径，但判定字段与分母必须与附件一致","把全量会员当实验对象、把退款单当有效订单或漏用观察窗——口径错误"],
    ["实验组/对照组分组与基线正确","实验组324人、对照组324人；9层（沉睡3×价值3）各36+36人；对照组为不触达自然复购基线","分组平衡是增量估计无偏的前提；对照组提供自然复购基线","附件02会员池台账、交付物会员复购明细/数据质量与口径核验","324+324=648；各层36+36；分组差异容差±0","允许层内比例微调说明，但两组规模与层内配比必须闭合","把触达组与未触达组人数算错、跨层混分或把排除会员编入实验组——分组错误"],
    ["增量人数与增量转化率计算正确","增量人数=实验组转化数-实验组人数×对照组转化率；增量转化率=实验组率-对照组率；两组转化{T_CONV_N}/{C_CONV_N}人，增量{INC_PERSONS:.0f}人、增量率{pct6(INC_RATE)}","增量必须扣除对照组自然复购基线，不能用实验组转化数直接当增量","附件01增量评估口径、交付物实验组增量复算/分层复盘","增量人数{INC_PERSONS:.0f}、增量率{pct6(INC_RATE)}；容差±0.000001","允许等价写法（如人数×对照组率），公式顺序与分母须一致","直接用实验组转化数当增量、忘记乘实验组人数或分母用错组——增量口径错误"],
    ["增量GMV与增量毛利核算正确","增量GMV=实验组GMV-实验组人数×对照组人均GMV；增量毛利同理；两组GMV{float(T_ST['gmv']):,.2f}/{float(C_ST['gmv']):,.2f}元、增量GMV{INC_GMV:,.2f}元、增量毛利{INC_MARGIN:,.2f}元","增量金额必须按人均基线折算，不能用GMV差直接替代（尽管本例两组人数相等结果相同，公式须体现口径）","附件04订单台账、交付物实验组增量复算/ROI核算","增量GMV{INC_GMV:,.2f}、增量毛利{INC_MARGIN:,.2f}；金额容差±0.01","允许用总数差并注明两组等人数，但须保留人均基线公式或等价推导","只算GMV不算毛利、毛利忘记减商品成本或把优惠让利重复计——金额错误"],
    ["分层复盘完整且分级正确","9层（沉睡L1/L2/L3×价值V1/V2/V3）全部输出两组人数、转化、率、GMV、毛利、人均与增量；按增量人数≥4/2~3/1/≤0分级，本例高4中4低1","分层复盘揭示召回效率随沉睡深度与价值层级的梯度，是预算分配依据","附件05分层矩阵/分级标准、交付物分层复盘","9层齐全；分级高4/中4/低1/负向0；容差±0层","允许调整分级阈值说明，但9层结构与增量排序必须正确","只给总增量不给分层、层数不全或分级与增量人数不符——复盘不完整"],
    ["ROI核算成本构成完整正确","召回总成本=短信{SMS_N}条×0.05+推送{PUSH_N}条×0.01+固定2000.00元={float(TOTAL_COST):,.2f}元；券核销让利{float(COUPON_TOTAL):,.2f}元已含于实付折让体现在毛利、不重复计入；ROI={ROI_MARGIN:.4f}、净收益{NET_MARGIN:,.2f}元","成本口径决定ROI可信度；券让利重复计入或漏计固定成本都会扭曲结论","附件03成本台账、交付物ROI核算","总成本{float(TOTAL_COST):,.2f}、ROI{ROI_MARGIN:.4f}；容差±0.01元/±0.0001","允许增列GMV口径ROI作参考，但毛利口径ROI为准","把券让利再加一遍、漏固定成本或ROI分母用错——成本核算错误"],
    ["数据质量与口径核验闭合","会员池720=纳入648+排除72；排除五类18+18+9+18+9=72；实验324+对照324；订单{N_ORDERS}笔拆分闭合；触达{N_TOUCHES}条=短信{SMS_N}+推送{PUSH_N}；会员口径与订单口径GMV勾稽差0","核验闭合是报告可审计的底线，任何一项不闭合即数据链断裂","附件05核验清单、交付物数据质量与口径核验","全部勾稽差=0；容差±0.005","允许增加核验项，但不得删减既有闭合项或改判据","只报结果不列核验、勾稽差非零或排除/噪声订单混入统计——核验失败"],
    ["边界与噪声处理正确","已取消/全额退款订单{ORD_NOISE_N}笔不计有效；排除会员窗口订单{ORD_BY_GROUP['未分组']}笔不混入实验统计；追加触达仅对首触后5日无有效订单的实验组会员","边界处理决定增量估计无偏性；噪声订单和排除会员订单是最易错点","附件02排除标记、附件04订单状态、交付物会员复购明细/订单快照","噪声{ORD_NOISE_N}笔、池外有效{ORD_BY_GROUP['未分组']}笔；容差±0","允许对追加触达规则做等价实现，但判定窗口与人群必须一致","把取消单当成交、把排除会员订单算进实验组或漏做追加触达判定——边界错误"],
    ["报告结构与可追溯性","交付物含结论总览/增量复算/分层复盘/ROI核算/数据质量核验/会员复购明细/快照底表；关键数字均为真实公式且可由附件独立复算","审计报告必须可复算，公式与快照底表保证证据链完整","交付物全部工作表、附件01~05","公式覆盖率高、回读零误差；关键结论与stats一致","允许调整sheet命名与排版，但结论-明细-底表三层结构必须保留","只给结论表无明细与底表、数字无法从附件复算——可追溯性失败"],
    ["沉睡召回增量治理洞察（加分项）","提出至少1条基于实算结果的治理建议，如向L1轻度沉睡高价值层倾斜预算、对L3重度沉睡层降低券面或改用push召回、按ROI{ROI_MARGIN:.2f}评估下轮战役规模、或关注券核销{COUPON_ORDERS}笔的让利效率","加分项考察把评估底稿转化为预算与策略决策的能力","交付物分层复盘/ROI核算/评估结论总览","建议必须引用具体层级、人数、金额或比例，不得为空泛表述","允许其他等价洞察，如按增量人均GMV{INC_AVG:,.2f}元排序层级或复盘追加触达贡献","只复述结论、无数据支撑，或建议绕过对照组直接放大投放——不构成加分"],
]

spec = {
 "tid": TID, "s2": "客户流失预警与召回工作流", "s3": "评估客户召回增量效果", "industry": "零售电商",
 "meta_hit": True, "skill_desc": skill_desc, "roles": roles, "ability": ability,
 "qualification": qualification,
 "prompt": prompt,
 "attach_list": "附件01_召回任务书与增量评估口径.xlsx；附件02_沉睡会员池与分组台账.xlsx；附件03_召回触达与成本台账.xlsx；附件04_观察窗订单与复购台账.xlsx；附件05_分层复盘与核验矩阵.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为增量评估不是单表统计。附件01固化增量口径、分层阈值、排除规则、触达与成本单价；附件02提供720家会员的沉睡天数、历史GMV、纳入标记、排除原因与实验组别；附件03提供触达明细与成本构成；附件04提供观察窗订单长表（状态/实付/成本/毛利/优惠/来源）；附件05提供9层矩阵、复盘分级、核验清单与ROI口径。缺任一附件，增量口径、分层复盘、成本核算或勾稽闭合均不能唯一复算。",
 "steps": steps,
 "golden": golden,
 "deliverable": f"沉睡会员召回增量评估报告.xlsx（deliverables/，10个工作表：评估结论总览/实验组增量复算/分层复盘/ROI核算/数据质量与口径核验/会员复购明细/会员池快照/订单快照/触达快照/口径说明，真实公式含OOXML缓存）",
 "long_attach2": "交付物含10张工作表：总览给出战役参数与核心KPI；增量复算保留两组人数/订单/转化/率/GMV/毛利/券核销与增量公式；分层复盘输出9层×两组指标与增量分级；ROI核算分解短信/推送/固定成本与券让利备查；核验表闭合会员池、分组、订单拆分、分层增量与金额勾稽；会员复购明细为648家逐户窗口聚合；三个快照表保存源数据供公式回溯。该底稿是战役复盘与下轮预算分配的执行依据，压缩会丢失证据链。",
 "rubrics": rubrics,
 "online": False, "difficulty": "high", "position": "CRM数据分析师",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "评估召回活动增量效果 \\|\\|\\| 构建增量评估口径 \\|\\|\\| 分层复盘与ROI核算 \\|\\|\\| 数据质量与口径核验 [3/6]"
task_md = f'''---
title: 评估客户召回增量效果 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估客户召回增量效果 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 评估客户召回增量效果 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）沉睡会员召回战役增量评估。会员池快照基准日2026-11-01，首轮触达日2026-11-08（双11启动日，短信+APP推送全渠道），追加触达日2026-11-13（对首触后5日无有效订单的实验组会员追加短信），观察窗2026-11-08~2026-11-21共14天。任务链路为增量评估口径构建→实验组/对照组核算→9层分层复盘→ROI核算→数据质量闭合。

## 与同波其他题区隔

- 本题是**评估客户召回增量效果**（组二meta），场景为**短信+push全渠道召回**的实验组/对照组增量评估；同波T2 `7709037467601833764` 为私域社群渠道（企微社群/社群券）召回增量评估，两题共享meta但渠道与证据链不同。
- 同波T3/T4为「构建客户流失特征」（组一meta），本题不做特征工程，只做召回效果评估。
- 本题只做**增量评估与ROI核算**，不做召回策略设计、触达配置或名单筛选。
- 核心证据是实验组/对照组分组台账、触达成本台账、观察窗订单长表与9层分层矩阵；增量=实验组值-实验组人数×对照组值÷对照组人数，对照组为不触达自然复购基线。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组二契约；ability 为 `[3/6]` 异常形态，verbatim 照抄（4个`|||`项+`[3/6]`后缀），spec.json 只写 `ability` 字段、不写 ability_options/ability_pick，compose_ability 原样透传。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 会员池：{len(MEMBERS)}家快照；纳入实验{len(VALID_MEMBERS)}家（实验组{N_T}+对照组{N_C}），排除{len(MEMBERS)-len(VALID_MEMBERS)}家（在途订单{EXCL_CNT['在途订单未完成']}+客诉{EXCL_CNT['客诉处理中']}+活动命中{EXCL_CNT['同期活动命中']}+状态异常{EXCL_CNT['会员状态异常']}+通道不可用{EXCL_CNT['触达通道不可用']}）。
- 转化：实验组{T_CONV_N}人（{pct6(T_RATE)}）、对照组{C_CONV_N}人（{pct6(C_RATE)}）；增量人数{INC_PERSONS:.0f}人、增量转化率{pct6(INC_RATE)}。
- 金额：实验组GMV{float(T_ST['gmv']):,.2f}元/毛利{float(T_ST['margin']):,.2f}元；对照组GMV{float(C_ST['gmv']):,.2f}元/毛利{float(C_ST['margin']):,.2f}元；增量GMV{INC_GMV:,.2f}元、增量毛利{INC_MARGIN:,.2f}元、增量人均GMV{INC_AVG:,.2f}元。
- 分层：9层全部正增量；高响应{GRADE_CNT['高响应']}层、中响应{GRADE_CNT['中响应']}层、低响应{GRADE_CNT['低响应']}层、负向{GRADE_CNT['负向']}层。
- 成本与ROI：触达{N_TOUCHES}条（短信{SMS_N}+推送{PUSH_N}，其中追加{len(WAVE2)}条）；总成本{float(TOTAL_COST):,.2f}元；券核销{COUPON_ORDERS}笔/{float(COUPON_TOTAL):,.2f}元；ROI{ROI_MARGIN:.4f}、净收益{NET_MARGIN:,.2f}元。
- 订单：{N_ORDERS}笔=有效{ORD_VALID_N}+噪声{ORD_NOISE_N}；有效按组实验{ORD_BY_GROUP['实验组']}+对照{ORD_BY_GROUP['对照组']}+未分组{ORD_BY_GROUP['未分组']}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_召回任务书与增量评估口径.xlsx、附件02_沉睡会员池与分组台账.xlsx、附件03_召回触达与成本台账.xlsx、附件04_观察窗订单与复购台账.xlsx、附件05_分层复盘与核验矩阵.xlsx
- `deliverables/`（1）：沉睡会员召回增量评估报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 评估客户召回增量效果 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估客户召回增量效果

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 评估客户召回增量效果 |
| 场景 | 沉睡会员召回战役增量评估：短信+push全渠道实验组/对照组增量口径、9层分层复盘、ROI核算 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：评估召回活动增量效果、构建增量评估口径、分层复盘与ROI核算、数据质量与口径核验（ability `[3/6]` 异常形态逐字照抄）。
- meta_hit=true；difficulty=high；online=false；无 ability_pick（spec 只写 ability 字段）。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 时间链：快照基准日2026-11-01→首轮触达2026-11-08→追加触达2026-11-13→观察窗2026-11-08~2026-11-21（14天）。
- 对象：{len(MEMBERS)}家沉睡会员快照（沉睡≥{DORM_MIN}天），剔除{len(MEMBERS)-len(VALID_MEMBERS)}家后纳入{len(VALID_MEMBERS)}家（实验{N_T}/对照{N_C}）。
- 分层：沉睡L1轻度90~179天/L2中度180~364天/L3重度≥365天 × 价值V1高≥3000/V2中1000~2999.99/V3低<1000，共9层各36+36。
- 增量口径：增量=实验组值-实验组人数×对照组值÷对照组人数；对照组=不触达自然复购基线。
- 成本：短信0.05元/条、APP推送0.01元/条、固定2000.00元；券让利已含实付折让体现在毛利、不重复计入。
- 触达：W1首轮短信+push全员；W2追加短信仅对首触后5日无有效订单实验组会员。

## 与同波题目的实质区隔

本题是「评估客户召回增量效果」P1题（组二meta），场景为**短信+push全渠道召回**。同波T2 `7709037467601833764`同为组二meta但场景为**私域社群渠道**（企微社群/社群券）召回增量评估，渠道、触达台账与证据链不同；同波T3/T4为组一「构建客户流失特征」，不做召回评估。本题只做增量评估与ROI核算，不做流失特征构建、触达策略配置或召回名单筛选。

## 关键数字（stats.json实算）

- 纳入{len(VALID_MEMBERS)}家（实验{N_T}/对照{N_C}）；转化实验{T_CONV_N}人（{pct6(T_RATE)}）、对照{C_CONV_N}人（{pct6(C_RATE)}）。
- 增量：人数{INC_PERSONS:.0f}、GMV{INC_GMV:,.2f}元、毛利{INC_MARGIN:,.2f}元、率{pct6(INC_RATE)}、人均GMV{INC_AVG:,.2f}元。
- 两组GMV：实验{float(T_ST['gmv']):,.2f}元/对照{float(C_ST['gmv']):,.2f}元；毛利{float(T_ST['margin']):,.2f}/{float(C_ST['margin']):,.2f}元。
- 分层：{len(STRATA)}层全正增量；分级{dict(GRADE_CNT)}。
- 成本{float(TOTAL_COST):,.2f}元（短信{float(SMS_COST):,.2f}+推送{float(PUSH_COST):,.2f}+固定{float(FIXED_COST):,.2f}）；ROI{ROI_MARGIN:.4f}、净收益{NET_MARGIN:,.2f}元。
- 订单{N_ORDERS}笔=有效{ORD_VALID_N}+噪声{ORD_NOISE_N}；触达{N_TOUCHES}条=短信{SMS_N}+推送{PUSH_N}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_召回任务书与增量评估口径.xlsx、附件02_沉睡会员池与分组台账.xlsx、附件03_召回触达与成本台账.xlsx、附件04_观察窗订单与复购台账.xlsx、附件05_分层复盘与核验矩阵.xlsx
- deliverables/：沉睡会员召回增量评估报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
 "tid": TID, "generated_date": TODAY,
 "snapshot_date": SNAP_DATE.isoformat(), "touch_date": TOUCH_DATE.isoformat(),
 "wave2_date": WAVE2_DATE.isoformat(), "win_start": WIN_START.isoformat(), "win_end": WIN_END.isoformat(),
 "dorm_min": DORM_MIN, "sms_price": float(SMS_PRICE), "push_price": float(PUSH_PRICE),
 "coupon_amount": float(COUPON_AMT), "fixed_cost_detail": {"supplier": float(FIXED_A), "creative": float(FIXED_B)},
 "member_summary": {m["id"]: dict(dorm_code=m["dorm_code"], val_code=m["val_code"], dorm_days=m["dorm"],
     hist_gmv=float(m["hist_gmv"]), included=m["included"], reason=m["reason"], group=m["group"],
     converted=m["converted"], orders=MSTATS[m["id"]]["orders"] if m["included"] else None,
     gmv=float(MSTATS[m["id"]]["gmv"]) if m["included"] else None) for m in MEMBERS},
 "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
 "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
 "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
 "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
 "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0,
                  "formula_semantics_errors": 0, "stats": "tmp/stats.json",
                  "treatment": {"n": N_T, "conv": T_CONV_N, "gmv": float(T_ST["gmv"])},
                  "control": {"n": N_C, "conv": C_CONV_N, "gmv": float(C_ST["gmv"])},
                  "incremental": {"persons": INC_PERSONS, "gmv": INC_GMV, "margin": INC_MARGIN},
                  "cost": float(TOTAL_COST), "roi": ROI_MARGIN}, ensure_ascii=False))
