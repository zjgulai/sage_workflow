#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037502481190710 获取支付渠道账单（棉朵BloomBaby 2026-11 五阵地×五通道支付对账）。

数据模型：
- 5 销售阵地 × 5 支付通道，实际在营组合 16 个（阵地-通道矩阵见附件01）
- 每组合 4 个周账单批次（W1~W4 覆盖 2026-11-01~11-30），应获取批次 64 个
- 账单流水=支付行+退款行；内部侧=订单流水+退款流水；资金侧=逐批到账流水
- 差异六类：账单缺失/内部订单缺失/金额不一致/费率错误/重复入账/跨期差异
- 结算/文件层另有：批次未获取、控制数不符、到账差异
全部数字实算，stats.json 计数闭合断言，金额勾稽差=0。
"""
import json, os, re, sys, zipfile, hashlib
import xml.etree.ElementTree as ET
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

TID = "7709037502481190710"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-11"
CUTOFF = date(2026, 11, 30)               # 对账期间截止日：结算日>该日即跨期
AMT_TOL = Decimal("0.005")                # 金额一致容差
FEE_TOL = Decimal("0.01")                 # 费率核对容差
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)
def serial(d): return float(to_excel(d))

# ---------------- 主数据 ----------------
SITES = [("TM","天猫"),("JD","京东"),("DY","抖音"),("MP","小程序"),("XHS","小红书")]
SITE_NAME = dict(SITES); SITE_CODE = {v:k for k,v in SITES}
CHANNELS = [("ALI","支付宝",Decimal("0.0060")),
            ("WXP","微信支付",Decimal("0.0060")),
            ("JDP","京东支付",Decimal("0.0050")),
            ("DYP","抖音支付",Decimal("0.0055")),
            ("UCP","银联云闪付",Decimal("0.0038"))]
CHAN_NAME = {c[0]:c[1] for c in CHANNELS}
CHAN_RATE = {c[0]:c[2] for c in CHANNELS}
COMBOS = [  # (site_code, chan_code) 在营阵地×通道组合，共16个
 ("TM","ALI"),("TM","WXP"),("TM","UCP"),
 ("JD","JDP"),("JD","WXP"),("JD","UCP"),
 ("DY","DYP"),("DY","WXP"),("DY","UCP"),
 ("MP","WXP"),("MP","ALI"),("MP","JDP"),("MP","UCP"),
 ("XHS","WXP"),("XHS","ALI"),("XHS","UCP"),
]
WEEKS = [("W1", date(2026,11,1),  date(2026,11,7)),
         ("W2", date(2026,11,8),  date(2026,11,14)),
         ("W3", date(2026,11,15), date(2026,11,21)),
         ("W4", date(2026,11,22), date(2026,11,30))]
BATCH_TXN = {   # 每批支付笔数区间（阵地-通道差异化）
 ("TM","ALI"):(6,8),("TM","WXP"):(4,5),("TM","UCP"):(3,4),
 ("JD","JDP"):(7,9),("JD","WXP"):(4,5),("JD","UCP"):(3,4),
 ("DY","DYP"):(8,10),("DY","WXP"):(4,5),("DY","UCP"):(3,4),
 ("MP","WXP"):(5,6),("MP","ALI"):(4,5),("MP","JDP"):(4,5),("MP","UCP"):(3,4),
 ("XHS","WXP"):(4,5),("XHS","ALI"):(4,5),("XHS","UCP"):(3,4),
}
MISSING_BATCH = ("DY","DYP","W2")        # 双11峰值周账单文件未获取
CTRL_BAD_BATCH = ("TM","WXP","W3")      # 净额控制数不符批次
REFUND_MAX_TRADE = date(2026,11,25)      # 晚于该日交易不再产生11月内退款
DIFF_TYPES = ["账单缺失","内部订单缺失","金额不一致","费率错误","重复入账","跨期差异"]

# 费率统一走 float+xr2 路径：与交付底稿 VLOOKUP+ROUND 公式逐位一致，
# 避免 Decimal 与 IEEE754 在 .xx5 边界产生 0.01 级分歧（公式语义校验要求缓存=复算值）。
def xr2(v): return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
RATE_F = {c[0]: float(c[2]) for c in CHANNELS}
def xfee(amt, chan): return xr2(float(amt) * RATE_F[chan])

# ---------------- 确定性随机 ----------------
class Rng:
    def __init__(self, seed): self.s = seed & 0xFFFFFFFF
    def u(self):
        self.s = (self.s * 1664525 + 1013904223) & 0xFFFFFFFF
        return self.s / 4294967296.0
    def ri(self, a, b): return a + int(self.u() * (b - a + 1))

def gen_amount(rng):
    r = rng.u()
    if r < 0.68:   a = 29.9 + rng.u() * 170.0     # 消耗品 29.9-199.9
    elif r < 0.90: a = 199.9 + rng.u() * 400.0    # 中件 199.9-599.9
    else:          a = 599.9 + rng.u() * 999.0    # 大件 599.9-1598.9
    return money(a)

def week_of_day(d):
    for w, s, e in WEEKS:
        if s <= d <= e: return w
    return None

def order_no_of(site_code, trade, seq):
    return f"{site_code}{trade:%Y%m%d}{seq:05d}"

# ---------------- 阶段1：内部订单 ----------------
ORDERS = []
o_seq = 0
for ci, (sc, cc) in enumerate(COMBOS):
    lo, hi = BATCH_TXN[(sc, cc)]
    for wi, (wk, ws, we) in enumerate(WEEKS):
        rng = Rng(7709037 + ci * 131 + wi * 17)
        n = lo + (ci * 3 + wi * 5) % (hi - lo + 1)
        nd = (we - ws).days + 1
        for k in range(n):
            o_seq += 1
            td = ws + timedelta(days=int(rng.u() * nd))
            ORDERS.append(dict(oid=f"IO-{o_seq:05d}", ono=order_no_of(sc, td, o_seq),
                               site=sc, chan=cc, trade=td, amount=gen_amount(rng),
                               week=wk, billed=True, status="已完成"))
order_by_oid = {o["oid"]: o for o in ORDERS}
order_by_ono = {o["ono"]: o for o in ORDERS}

# 账单缺失：缺失批次全部订单 + 散布6笔（保证互不相同）
_cand = [o for o in ORDERS if (o["site"], o["chan"], o["week"]) != MISSING_BATCH]
scattered = set()
_step = max(1, len(_cand) // 6)
for j in range(6):
    scattered.add(_cand[(11 + j * _step) % len(_cand)]["oid"])
assert len(scattered) == 6
for o in ORDERS:
    if (o["site"], o["chan"], o["week"]) == MISSING_BATCH or o["oid"] in scattered:
        o["billed"] = False

# ---------------- 阶段2：内部退款流水 ----------------
REFUNDS = []
r_seq = 0
for o in ORDERS:
    if not o["billed"] or o["trade"] > REFUND_MAX_TRADE:
        continue
    rng = Rng(int(o["oid"].split("-")[1]) * 31 + 7)
    if rng.u() >= 0.10:
        continue
    if rng.u() < 0.55:
        ramt = o["amount"]
    else:
        ramt = money(o["amount"] * D("0.4") + money(o["amount"] * D("0.4")) * D(str(round(rng.u(), 2))))
    ramt = money(min(ramt, o["amount"]))
    rd = min(o["trade"] + timedelta(days=rng.ri(2, 6)), CUTOFF)
    wk = week_of_day(rd)
    if wk is None:
        continue
    r_seq += 1
    REFUNDS.append(dict(rid=f"RF-{r_seq:04d}", ono=o["ono"], site=o["site"], chan=o["chan"],
                        order=o, rdate=rd, amount=ramt, week=wk,
                        billed=True, status="已退款"))
refund_by_ono = {r["ono"]: r for r in REFUNDS}
for j in range(3):
    REFUNDS[(j * 13 + 5) % len(REFUNDS)]["billed"] = False     # 退款账单缺失3笔

# ---------------- 阶段3：渠道账单批次与流水 ----------------
BATCHES = {}
for sc, cc in COMBOS:
    for wk, ws, we in WEEKS:
        BATCHES[(sc, cc, wk)] = dict(id=f"{sc}-{cc}-202611-{wk}", site=sc, chan=cc,
                                     week=wk, wstart=ws, wend=we, obtained=True)
BATCHES[MISSING_BATCH]["obtained"] = False

pay_seq = {c[0]: 0 for c in CHANNELS}
ref_seq = {c[0]: 0 for c in CHANNELS}
BILL = []          # 全部账单行（支付+退款，生成序）
DUP_GROUPS = []    # 重复入账组（额外行索引）

def settle_lag(idx): return 1 + (idx % 3)
def settle_of(td, idx): return td + timedelta(days=settle_lag(idx))

p_idx = 0
for o in ORDERS:
    if not o["billed"]:
        continue
    batch = BATCHES[(o["site"], o["chan"], o["week"])]
    if not batch["obtained"]:
        continue
    p_idx += 1
    pay_seq[o["chan"]] += 1
    amt, fee = o["amount"], D(str(xfee(o["amount"], o["chan"])))
    flag = {}
    h = (p_idx * 37 + 11) % 100
    if h in (3, 14, 27, 41, 52, 66, 78, 89, 96):              # 金额不一致 9档
        amt = money(amt + D(str([0.01, -0.5, 1.0, -2.0, 0.1, 3.0, -0.01, 0.8, -1.5][h % 9])))
        flag["amt_diff"] = True
    elif h in (8, 23, 35, 47, 59, 71, 83):                   # 费率错误 7档
        fee = D(str(xr2(float(amt) * (RATE_F[o["chan"]] + 0.001))))
        flag["fee_err"] = True
    BILL.append(dict(bid=batch["id"], site=o["site"], chan=o["chan"], typ="支付",
                     tdate=o["trade"], sdate=settle_of(o["trade"], p_idx),
                     serial=f"{o['chan']}-{o['trade']:%Y%m%d}-{pay_seq[o['chan']]:05d}",
                     ono=o["ono"], tamt=amt, fee=fee, ramt=D("0.00"),
                     net=money(amt - fee), dup_extra=False, idx=p_idx, order=o, **flag))

# 重复入账：选4笔已出账单支付行，各复制一行（新流水号，同平台订单号）
dup_src = [b for b in BILL if b["typ"] == "支付" and not b.get("amt_diff") and not b.get("fee_err")]
_dup_idx = sorted({0, len(dup_src)//4, len(dup_src)//2, (3*len(dup_src))//4})[:4]
dup_src = [dup_src[i] for i in _dup_idx]
assert len(dup_src) == 4
for src in dup_src:
    pay_seq[src["chan"]] += 1
    dup = dict(src)
    dup["serial"] = f"{src['chan']}-{src['tdate']:%Y%m%d}-{pay_seq[src['chan']]:05d}"
    dup["dup_extra"] = True
    dup["idx"] = src["idx"]
    BILL.append(dup)
    DUP_GROUPS.append(src["ono"])

# 内部订单缺失（账单孤儿行）：8笔正常 + 1笔平台订单号缺失
orphan_base = [("TM","ALI"),("JD","WXP"),("DY","UCP"),("MP","WXP"),("XHS","ALI"),("JD","UCP"),("MP","JDP"),("TM","UCP")]
for j, (sc, cc) in enumerate(orphan_base):
    wk = WEEKS[(j * 2 + 1) % 4][0]
    batch = BATCHES[(sc, cc, wk)]
    if not batch["obtained"]:
        wk = "W1"; batch = BATCHES[(sc, cc, wk)]
    rng = Rng(555000 + j)
    td = batch["wstart"] + timedelta(days=rng.ri(0, (batch["wend"]-batch["wstart"]).days))
    p_idx += 1
    pay_seq[cc] += 1
    amt = gen_amount(rng); fee = D(str(xfee(amt, cc)))
    BILL.append(dict(bid=batch["id"], site=sc, chan=cc, typ="支付",
                     tdate=td, sdate=settle_of(td, p_idx),
                     serial=f"{cc}-{td:%Y%m%d}-{pay_seq[cc]:05d}",
                     ono=f"ORPH-{j:02d}-{td:%m%d}" + ("" if j < 7 else ""),
                     tamt=amt, fee=fee, ramt=D("0.00"), net=money(amt - fee),
                     dup_extra=False, idx=p_idx, order=None))
# 1笔平台订单号缺失（字段不完整）
batch = BATCHES[("XHS","UCP","W4")]
rng = Rng(777001)
td = batch["wstart"] + timedelta(days=3)
p_idx += 1; pay_seq["UCP"] += 1
amt = gen_amount(rng); fee = D(str(xfee(amt, "UCP")))
BILL.append(dict(bid=batch["id"], site="XHS", chan="UCP", typ="支付",
                 tdate=td, sdate=settle_of(td, p_idx),
                 serial=f"UCP-{td:%Y%m%d}-{pay_seq['UCP']:05d}",
                 ono=None, tamt=amt, fee=fee, ramt=D("0.00"), net=money(amt - fee),
                 dup_extra=False, idx=p_idx, order=None, blank_order=True))
# 净额勾稽异常行：1笔结算净额与公式不符（文件层发现）
# 选一笔正常支付行改净额（不改明细字段）→ 该行参与匹配但文件完整性报异常
for b in BILL:
    if b["typ"] == "支付" and b["bid"] == "JD-JDP-202611-W1" and not b.get("amt_diff"):
        b["net_bad"] = True
        b["net"] = money(b["tamt"] - b["fee"] + D("0.02"))
        break

# 退款账单行
r_idx = 0
for r in REFUNDS:
    batch = BATCHES[(r["site"], r["chan"], r["week"])]
    if not batch["obtained"] or not r["billed"]:
        continue
    r_idx += 1
    ref_seq[r["chan"]] += 1
    amt = r["amount"]
    flag = {}
    h = (r_idx * 53 + 7) % 100
    if h in (11, 34, 67):                    # 退款金额不一致 3档
        amt = money(amt + D(str([0.01, -1.0, 0.5][h % 3])))
        flag["amt_diff"] = True
    BILL.append(dict(bid=batch["id"], site=r["site"], chan=r["chan"], typ="退款",
                     tdate=r["rdate"], sdate=settle_of(r["rdate"], 9000 + r_idx),
                     serial=f"R{r['chan']}-{r['rdate']:%m%d}-{ref_seq[r['chan']]:05d}",
                     ono=r["ono"], tamt=D("0.00"), fee=D("0.00"), ramt=amt,
                     net=money(-amt), dup_extra=False, idx=9000 + r_idx,
                     order=r["order"], refund=r, **flag))
# 退款孤儿行 2笔（内部无退款流水）
for j, (sc, cc) in enumerate([("TM","WXP"),("MP","ALI")]):
    wk = WEEKS[(j + 2) % 4][0]
    batch = BATCHES[(sc, cc, wk)]
    if not batch["obtained"]:
        wk, batch = "W1", BATCHES[(sc, cc, "W1")]
    rng = Rng(888000 + j)
    rd = batch["wstart"] + timedelta(days=rng.ri(0, (batch["wend"]-batch["wstart"]).days))
    ref_seq[cc] += 1
    ramt = money(rng.ri(2990, 129900) / 100)
    BILL.append(dict(bid=batch["id"], site=sc, chan=cc, typ="退款",
                     tdate=rd, sdate=settle_of(rd, 9500 + j),
                     serial=f"R{cc}-{rd:%m%d}-{ref_seq[cc]:05d}",
                     ono=f"ORFR-{j:02d}", tamt=D("0.00"), fee=D("0.00"), ramt=ramt,
                     net=money(-ramt), dup_extra=False, idx=9500 + j, order=None))
# 退款重复入账 1组
_ref_dups = [b for b in BILL if b["typ"] == "退款" and b.get("order") and not b.get("amt_diff")]
if _ref_dups:
    src = _ref_dups[len(_ref_dups)//2]
    ref_seq[src["chan"]] += 1
    dup = dict(src)
    dup["serial"] = f"R{src['chan']}-{src['tdate']:%m%d}-{ref_seq[src['chan']]:05d}"
    dup["dup_extra"] = True
    BILL.append(dup)
    DUP_GROUPS.append(("REF", src["ono"]))

# 账单行排序：按批次→类型→生成序（支付在前退款在后）
BILL.sort(key=lambda b: (b["bid"], 0 if b["typ"] == "支付" else 1, b["idx"]))
for i, b in enumerate(BILL):
    b["row"] = i

# ---------------- 阶段4：批次控制数与到账流水 ----------------
def batch_detail(bid):
    return [b for b in BILL if b["bid"] == bid]

CTRL = {}
for key, bt in BATCHES.items():
    det = batch_detail(bt["id"])
    if bt["obtained"]:
        cnt = len(det)
        tamt = sum((b["tamt"] for b in det), D("0.00"))
        fee = sum((b["fee"] for b in det), D("0.00"))
        ramt = sum((b["ramt"] for b in det), D("0.00"))
        net = sum((b["net"] for b in det), D("0.00"))
        CTRL[bt["id"]] = dict(cnt=cnt, tamt=money(tamt), fee=money(fee),
                              ramt=money(ramt), net=money(net))
    else:
        # 缺失批次：门户侧声明控制数=按内部订单应结算口径估算
        ords = [o for o in ORDERS if (o["site"], o["chan"], o["week"]) == key]
        net = sum((o["amount"] - D(str(xfee(o["amount"], o["chan"]))) for o in ords), D("0.00"))
        tamt = sum((o["amount"] for o in ords), D("0.00"))
        fee = sum((D(str(xfee(o["amount"], o["chan"]))) for o in ords), D("0.00"))
        CTRL[bt["id"]] = dict(cnt=len(ords), tamt=money(tamt), fee=money(fee),
                              ramt=D("0.00"), net=money(net))
# 控制数不符注入：净额控制数声明值 +66.66
CTRL_BAD_ID = BATCHES[CTRL_BAD_BATCH]["id"]
CTRL[CTRL_BAD_ID]["net"] = money(CTRL[CTRL_BAD_ID]["net"] + D("66.66"))
CTRL_BAD_DELTA = D("66.66")
for bt in BATCHES.values():
    bt["ctrl"] = CTRL[bt["id"]]
    bt["fctrl"] = "FC-" + hashlib.md5(bt["id"].encode()).hexdigest()[:10].upper()

# 到账流水：逐批一条；到账金额=批次净额中结算日<=CUTOFF部分；注入4笔差异
ARRIVALS = []
a_seq = 0
arr_bad = {}
_arr_eligible = [k for k in sorted(BATCHES, key=lambda k: (COMBOS.index((k[0], k[1])), WEEKS.index(next(w for w in WEEKS if w[0] == k[2]))))
                 if BATCHES[k]["obtained"] and k[2] in ("W1", "W2", "W3")]
_arr_pick = {_arr_eligible[i] for i in (3, 17, 29, 41)}
for key in sorted(BATCHES, key=lambda k: (COMBOS.index((k[0], k[1])), WEEKS.index(next(w for w in WEEKS if w[0] == k[2])))):
    bt = BATCHES[key]
    a_seq += 1
    if bt["obtained"]:
        det = batch_detail(bt["id"])
        exp_nov = sum((b["net"] for b in det if b["sdate"] <= CUTOFF), D("0.00"))
    else:
        exp_nov = bt["ctrl"]["net"]      # 缺失批次到账=其应结算净额（W2全部11月内结算）
    actual = exp_nov
    if key in _arr_pick:
        delta = D(str([88.00, -120.50, 66.00, -35.20][sorted(_arr_pick).index(key) % 4]))
        actual = money(exp_nov + delta)
        arr_bad[bt["id"]] = delta
    ARRIVALS.append(dict(aid=f"AR-{a_seq:03d}", bid=bt["id"], site=bt["site"], chan=bt["chan"],
                         adate=bt["wend"] + timedelta(days=2), amt=money(actual),
                         bank=f"BOC{bt['wend']:%Y%m%d}{a_seq:04d}", exp=money(exp_nov)))

# ---------------- 阶段5：逐笔匹配与差异分类 ----------------
# 内部侧快照（供公式/实算共用）
INT_ORD = {o["ono"]: o for o in ORDERS}
INT_REF = {r["ono"]: r for r in REFUNDS}

def contract_fee(amt, chan): return D(str(xfee(amt, chan)))
def order_net(o): return money(o["amount"] - contract_fee(o["amount"], o["chan"]))

MATCH = []   # 逐笔对账行（账单行+内部孤儿行）
for b in BILL:
    ono = b["ono"]
    if b["typ"] == "支付":
        o = INT_ORD.get(ono) if ono else None
        int_amt = o["amount"] if o else D("0.00")
        int_fee = contract_fee(int_amt, b["chan"]) if o else D("0.00")
        int_net = order_net(o) if o else D("0.00")
        int_ref = refund_by_ono.get(ono)
        p_amt = int_ref["amount"] if int_ref else D("0.00")
    else:
        r = INT_REF.get(ono) if ono else None
        int_amt = r["order"]["amount"] if r else D("0.00")   # 关联原单金额（展示）
        p_amt = r["amount"] if r else D("0.00")
        int_net = money(-p_amt) if r else D("0.00")
        int_fee = D("0.00")
    # 净额勾稽差：账单净额 与 交易-费-退 的偏差（net_bad注入行=0.02）
    net_gap = abs(b["net"] - money(b["tamt"] - b["fee"] - b["ramt"]))
    # 差异判定（与Excel公式同优先级：内部缺失>重复>金额>费率>跨期）
    if b["dup_extra"]:
        dtype = "重复入账"
    elif b["typ"] == "支付" and int_amt == 0:
        dtype = "内部订单缺失"
    elif b["typ"] == "退款" and p_amt == 0:
        dtype = "内部订单缺失"
    elif b["typ"] == "支付" and (abs(b["tamt"] - int_amt) > AMT_TOL or net_gap > AMT_TOL):
        dtype = "金额不一致"
    elif b["typ"] == "退款" and (abs(b["ramt"] - p_amt) > AMT_TOL or net_gap > AMT_TOL):
        dtype = "金额不一致"
    elif b["typ"] == "支付" and abs(float(b["fee"]) - xr2(float(b["tamt"]) * RATE_F[b["chan"]])) > 0.01:
        dtype = "费率错误"
    elif b["sdate"] > CUTOFF:
        dtype = "跨期差异"
    else:
        dtype = "无差异"
    # 内部应计净额：支付行=订单金额-合同费；退款行=-退款金额；无对应=0
    # 重复追加行无第二笔内部记录，q_net=0（内部净额只计一次，重复净额全额计入净差）
    if b["dup_extra"]:
        q_net = D("0.00")
    elif b["typ"] == "支付":
        q_net = order_net(o) if o else D("0.00")
    else:
        q_net = money(-p_amt) if (INT_REF.get(ono) if ono else None) else D("0.00")
    MATCH.append(dict(src="账单", bid=b["bid"], site=b["site"], chan=b["chan"], typ=b["typ"],
                      tdate=b["tdate"], sdate=b["sdate"], serial=b["serial"], ono=ono or "",
                      tamt=b["tamt"], fee=b["fee"], ramt=b["ramt"], net=b["net"],
                      i_amt=int_amt, i_ref=p_amt, q_net=q_net, dtype=dtype, net_gap=net_gap,
                      dup=b["dup_extra"], blank=bool(b.get("blank_order")),
                      net_bad=bool(b.get("net_bad")), order=o, refund=(b.get("refund") or (INT_REF.get(ono) if ono else None))))
# 内部孤儿行：账单缺失
for o in ORDERS:
    if o["billed"]:
        continue
    q_net = order_net(o)
    MATCH.append(dict(src="内部", bid="—", site=o["site"], chan=o["chan"], typ="支付",
                      tdate=o["trade"], sdate=None, serial="—", ono=o["ono"],
                      tamt=D("0.00"), fee=D("0.00"), ramt=D("0.00"), net=D("0.00"),
                      i_amt=o["amount"], i_ref=D("0.00"), q_net=q_net, net_gap=D("0.00"),
                      dtype="账单缺失", dup=False, blank=False, net_bad=False,
                      order=o, refund=None, unbilled_order=True))
for r in REFUNDS:
    if r["billed"]:
        continue
    MATCH.append(dict(src="内部", bid="—", site=r["site"], chan=r["chan"], typ="退款",
                      tdate=r["rdate"], sdate=None, serial="—", ono=r["ono"],
                      tamt=D("0.00"), fee=D("0.00"), ramt=D("0.00"), net=D("0.00"),
                      i_amt=r["order"]["amount"], i_ref=r["amount"], q_net=money(-r["amount"]),
                      net_gap=D("0.00"),
                      dtype="账单缺失", dup=False, blank=False, net_bad=False,
                      order=r["order"], refund=r, unbilled_refund=True))
# 内部孤儿行按生成序排到最后；账单行已按批次排序
bill_rows = [m for m in MATCH if m["src"] == "账单"]
int_rows = [m for m in MATCH if m["src"] == "内部"]
MATCH = bill_rows + int_rows
for i, m in enumerate(MATCH):
    m["row"] = i
    # 净差贡献 = 账单侧净额 - 内部应计净额
    m["contrib"] = money(m["net"] - m["q_net"])
    # 金额差/费率差（供Excel公式同义复算）
    if m["typ"] == "退款":
        m["amt_gap"] = abs(m["ramt"] - m["i_ref"])
        m["fee_gap"] = D("0.00")
    else:
        m["amt_gap"] = abs(m["tamt"] - m["i_amt"])
        # 与底稿 S 列公式 |L-ROUND(K*VLOOKUP)| 同路径复算，保证缓存=公式值
        m["fee_gap"] = (abs(float(m["fee"]) - xr2(float(m["tamt"]) * RATE_F[m["chan"]]))
                        if m["src"] == "账单" else 0.0)
    m["cross"] = bool(m["src"] == "账单" and m["sdate"] and m["sdate"] > CUTOFF)

# ---------------- 阶段6：结算层差异 ----------------
SETTLE_DIFFS = []
# 6.1 批次未获取
mb = BATCHES[MISSING_BATCH]
mb_arr = next(a for a in ARRIVALS if a["bid"] == mb["id"])
SETTLE_DIFFS.append(dict(layer="结算", dtype="账单缺失", bid=mb["id"], site=mb["site"], chan=mb["chan"],
                          ref="批次未获取", chan_amt=mb_arr["amt"], int_amt=D("0.00"),
                          gap=mb_arr["amt"], note="账单文件未获取，到账金额无法核销"))
# 6.2 控制数不符
cb_det = batch_detail(CTRL_BAD_ID)
cb_net = sum((b["net"] for b in cb_det), D("0.00"))
SETTLE_DIFFS.append(dict(layer="文件", dtype="金额不一致", bid=CTRL_BAD_ID, site="TM", chan="WXP",
                          ref="净额控制数不符", chan_amt=CTRL[CTRL_BAD_ID]["net"], int_amt=cb_net,
                          gap=CTRL_BAD_DELTA, note="文件控制数与明细合计不符，需重新获取核对"))
# 6.3 到账差异
for a in ARRIVALS:
    if a["bid"] in arr_bad:
        SETTLE_DIFFS.append(dict(layer="结算", dtype="金额不一致", bid=a["bid"], site=a["site"], chan=a["chan"],
                                  ref=a["aid"], chan_amt=a["amt"], int_amt=a["exp"],
                                  gap=money(a["amt"] - a["exp"]), note="到账金额与应结算净额不符"))

# ---------------- 阶段7：汇总与断言 ----------------
CNT_DTYPE = Counter(m["dtype"] for m in MATCH if m["dtype"] != "无差异")
CNT_DTYPE["无差异"] = sum(1 for m in MATCH if m["dtype"] == "无差异")
N_BILL = sum(1 for m in MATCH if m["src"] == "账单")
N_INT = len(MATCH) - N_BILL
N_PAY_BILL = sum(1 for m in MATCH if m["src"] == "账单" and m["typ"] == "支付")
N_REF_BILL = N_BILL - N_PAY_BILL
N_ORDERS = len(ORDERS); N_BILLED_ORD = sum(1 for o in ORDERS if o["billed"])
N_UNBILLED_ORD = N_ORDERS - N_BILLED_ORD
N_REFUNDS = len(REFUNDS); N_BILLED_REF = sum(1 for r in REFUNDS if r["billed"])
N_UNBILLED_REF = N_REFUNDS - N_BILLED_REF
BILL_NET = sum((m["net"] for m in MATCH if m["src"] == "账单"), D("0.00"))
INT_NET = sum((m["q_net"] for m in MATCH), D("0.00"))
NET_GAP = money(BILL_NET - INT_NET)
CONTRIB_SUM = sum((m["contrib"] for m in MATCH), D("0.00"))
# 净差分解勾稽：Σcontrib 按类型 = NET_GAP
CONTRIB_BY_TYPE = {t: sum((m["contrib"] for m in MATCH if m["dtype"] == t), D("0.00")) for t in DIFF_TYPES}
# 断言
assert len(COMBOS) == 16 and len(BATCHES) == 64
assert len([b for b in BATCHES.values() if b["obtained"]]) == 63
assert N_BILLED_ORD + N_UNBILLED_ORD == N_ORDERS
assert N_PAY_BILL + N_REF_BILL == N_BILL
assert N_BILLED_REF + N_UNBILLED_REF == N_REFUNDS
# 账单行净额勾稽=交易-费-退（net_bad行除外）
for b in BILL:
    if b.get("net_bad"):
        assert b["net"] == money(b["tamt"] - b["fee"] + D("0.02"))
    else:
        assert b["net"] == money(b["tamt"] - b["fee"] - b["ramt"]), b["bid"]
# 批次控制数=明细合计（已获取批次，CTRL_BAD除净额声明）
for bt in BATCHES.values():
    if not bt["obtained"]:
        continue
    det = batch_detail(bt["id"])
    c = bt["ctrl"]
    assert c["cnt"] == len(det), bt["id"]
    assert c["tamt"] == money(sum((b["tamt"] for b in det), D("0.00"))), bt["id"]
    assert c["fee"] == money(sum((b["fee"] for b in det), D("0.00"))), bt["id"]
    assert c["ramt"] == money(sum((b["ramt"] for b in det), D("0.00"))), bt["id"]
    det_net = money(sum((b["net"] for b in det), D("0.00")))
    if bt["id"] == CTRL_BAD_ID:
        assert c["net"] == money(det_net + CTRL_BAD_DELTA)
    else:
        assert c["net"] == det_net, bt["id"]
# 到账勾稽：已获取批次 应到账+跨期未到账=批次净额（到账差异批次除外）
arr_by_bid = {a["bid"]: a for a in ARRIVALS}
cross_pending = defaultdict(lambda: D("0.00"))
for m in MATCH:
    if m["src"] == "账单" and m["cross"]:
        cross_pending[m["bid"]] += m["net"]
for bt in BATCHES.values():
    if not bt["obtained"]:
        continue
    det_net = money(sum((b["net"] for b in batch_detail(bt["id"])), D("0.00")))
    a = arr_by_bid[bt["id"]]
    pend = money(cross_pending.get(bt["id"], D("0.00")))
    exp = money(det_net - pend)
    assert a["exp"] == exp, (bt["id"], a["exp"], exp)
# 净差勾稽
assert CONTRIB_SUM == NET_GAP == money(BILL_NET - INT_NET)
for t in DIFF_TYPES:
    assert CONTRIB_BY_TYPE[t] == sum((m["contrib"] for m in MATCH if m["dtype"] == t), D("0.00"))
print("orders=", N_ORDERS, "billed=", N_BILLED_ORD, "unbilled=", N_UNBILLED_ORD,
      "refunds=", N_REFUNDS, "billed_ref=", N_BILLED_REF, "unbilled_ref=", N_UNBILLED_REF)
print("bill_rows=", N_BILL, "pay=", N_PAY_BILL, "ref=", N_REF_BILL,
      "match_rows=", len(MATCH), "internal_rows=", N_INT)
print("dtype:", dict(CNT_DTYPE))
print("settle_diffs=", len(SETTLE_DIFFS), "arr_bad=", len(arr_bad))
print("bill_net=", BILL_NET, "int_net=", INT_NET, "net_gap=", NET_GAP)
print("contrib_by_type=", {k: str(v) for k, v in CONTRIB_BY_TYPE.items()})
print("cross_records=", sum(1 for m in MATCH if m["cross"]),
      "cross_net=", money(sum((m["net"] for m in MATCH if m["cross"]), D("0.00"))))
print("dup_groups=", len(DUP_GROUPS), "ctrl_bad=", CTRL_BAD_ID, "missing=", MISSING_BATCH)
# ==================== PART2: xlsx helpers + attachments ====================
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'
DATEFMT = "yyyy-mm-dd"

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- 附件01：支付对账任务书与口径规则 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"对账任务书",f"{ENTITY} · 支付对账与差错工作流任务书",["项目","内容"],[
 ["对账主体",f"{COMPANY}（品牌：{ENTITY}）零售电商"],
 ["对账对象","5个销售阵地×5个支付通道的渠道账单与内部订单/退款/到账流水"],
 ["对账期间","2026-11-01至2026-11-30（自然月，对账基准日2026-11-30）"],
 ["销售阵地","天猫、京东、抖音、小程序、小红书（5个）"],
 ["支付通道","支付宝、微信支付、京东支付、抖音支付、银联云闪付（5个）"],
 ["账单批次","阵地×通道×周，W1(11-01~07)/W2(11-08~14)/W3(11-15~21)/W4(11-22~30)，应获取64批"],
 ["工作流程","获取支付渠道账单→完整性核验→逐笔交易对账→差异分类定位→净额汇总与净差分解→差错处理建议输出"],
 ["输出要求","月末对账底稿：结论总览+完整性核验+逐笔匹配+差异定位+渠道净额汇总+差错处理建议+统计核验"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"阵地通道覆盖矩阵",f"{ENTITY} · 在营阵地×通道覆盖矩阵",["销售阵地","支付宝","微信支付","京东支付","抖音支付","银联云闪付","在营组合数"],
 [[s[1], "✓" if (s[0],"ALI") in COMBOS else "—", "✓" if (s[0],"WXP") in COMBOS else "—",
   "✓" if (s[0],"JDP") in COMBOS else "—", "✓" if (s[0],"DYP") in COMBOS else "—",
   "✓" if (s[0],"UCP") in COMBOS else "—",
   sum(1 for c in COMBOS if c[0]==s[0])] for s in SITES],
 [14,12,12,12,12,14,12],None,
 ["阵地-通道组合共16个；✓=在营（有账单批次），—=未开通。微信支付与银联云闪付全阵地覆盖。"])
sheet_table(wb,"费率与差异口径",f"{ENTITY} · 费率、匹配键与差异口径",["口径项","规则","说明"],[
 ["合同费率", "支付宝0.6000%；微信支付0.6000%；京东支付0.5000%；抖音支付0.5500%；银联云闪付0.3800%","渠道手续费=交易金额×合同费率，ROUND_HALF_UP保留2位"],
 ["匹配键","支付行按平台订单号匹配内部订单；退款行按平台订单号匹配内部退款流水","平台订单号全局唯一"],
 ["账单净额","支付行净额=交易金额-渠道手续费-退款金额；退款行净额=-退款金额","净额勾稽差>0.005元判定净额异常"],
 ["内部应计净额","支付=订单金额-ROUND(订单金额×合同费率,2)；退款=-退款金额","内部口径不重复计退款"],
 ["金额容差","|渠道金额-内部金额|>0.005元判不一致","退款比对退款金额，支付比对交易金额"],
 ["费率容差","|渠道手续费-交易金额×合同费率|>0.01元判费率错误","仅支付行适用"],
 ["跨期判定","结算日>2026-11-30即跨期差异","跨期净额不计入11月到账，单独披露"],
 ["重复入账","同一渠道支付流水号出现多行，追加行为重复入账","重复追加行内部应计净额按0计"],
 ["账单缺失","内部订单/退款无对应账单行；或账单批次文件未获取","含批次级未获取"],
 ["内部订单缺失","账单行无对应内部订单/退款记录","含平台订单号缺失等无法匹配情形"],
 ["净差贡献","逐笔=账单侧净额-内部应计净额","分类型合计=净差合计，勾稽差=0"]],
 [16,56,72])
sheet_table(wb,"批次与连续性规则",f"{ENTITY} · 批次连续性与获取规则",["项目","规则","说明"],[
 ["批次定义","批次号=阵地代码-通道代码-202611-周次","16组合×4周=64个应获取批次"],
 ["批次连续性","每组合W1~W4四周批次在渠道门户台账中连续登记","台账在册批次数=应有批次数"],
 ["获取状态","已获取=账单文件已下载并通过控制数核验；未获取=文件缺失待补取","未获取批次按内部订单口径估算应结算净额"],
 ["文件控制数","渠道账单文件MD5校验位","控制数不符需重新获取核对"],
 ["到账核对","银行到账金额 vs 批次净额中结算日≤2026-11-30部分","跨期部分不计入11月到账"],
 ["差错分层","交易层六类差异+文件/结算层差异（未获取、控制数不符、到账差异）","分层定位、分别处理"]],
 [18,56,72])
wb.save(os.path.join(ATT,"附件01_支付对账任务书与口径规则.xlsx"))

# ---------- 附件02：渠道账单批次台账 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
bt_rows=[]
for key in sorted(BATCHES, key=lambda k: (COMBOS.index((k[0],k[1])), WEEKS.index(next(w for w in WEEKS if w[0]==k[2])))):
    bt=BATCHES[key]; c=bt["ctrl"]
    bt_rows.append([bt["id"], SITE_NAME[bt["site"]], CHAN_NAME[bt["chan"]], bt["wstart"], bt["wend"],
                    "已获取" if bt["obtained"] else "未获取",
                    (bt["wend"]+timedelta(days=1)).isoformat() if bt["obtained"] else "—",
                    c["cnt"], f2(c["tamt"]), f2(c["fee"]), f2(c["ramt"]), f2(c["net"]), bt["fctrl"]])
sheet_table(wb,"批次台账",f"{ENTITY} · 支付渠道账单批次台账（2026-11）",
 ["批次号","销售阵地","支付通道","账期起","账期止","获取状态","获取时间","声明笔数","声明交易金额","声明手续费","声明退款金额","声明净额","文件控制数"],
 bt_rows,[22,10,12,12,12,10,14,10,14,12,14,14,16],
 {4:DATEFMT,5:DATEFMT,8:INT,9:NUM2,10:NUM2,11:NUM2,12:NUM2},
 ["声明控制数为渠道门户登记口径；未获取批次控制数为门户可见声明值，文件待补取。金额单位元。"])
sheet_table(wb,"获取规则说明",f"{ENTITY} · 批次台账口径",["字段","说明"],[
 ["批次号","阵地代码-通道代码-202611-周次；周次W1~W4覆盖11月全月"],
 ["获取状态","已获取=账单文件已下载；未获取=渠道文件缺失/下载失败，需重新获取"],
 ["声明控制数","渠道侧登记的笔数与金额合计，用于文件完整性核验"],
 ["文件控制数","账单文件校验位，重新获取后应复核一致"],
 ["获取时间","账单文件成功下载入库时间；未获取批次为空"]],
 [16,110])
wb.save(os.path.join(ATT,"附件02_渠道账单批次台账.xlsx"))

# ---------- 附件03：渠道账单流水明细 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
det_rows=[]
for b in BILL:
    det_rows.append([b["bid"], SITE_NAME[b["site"]], CHAN_NAME[b["chan"]], b["typ"], b["tdate"], b["sdate"],
                     b["serial"], b["ono"] or "", f2(b["tamt"]), f2(b["fee"]), f2(b["ramt"]), f2(b["net"])])
sheet_table(wb,"账单流水明细",f"{ENTITY} · 渠道账单流水明细（支付+退款行）",
 ["账单批次号","销售阵地","支付通道","交易类型","交易日","结算日","支付流水号","平台订单号","交易金额","渠道手续费","退款金额","结算净额"],
 det_rows,[22,10,12,10,12,12,26,20,12,12,12,12],
 {5:DATEFMT,6:DATEFMT,9:NUM2,10:NUM2,11:NUM2,12:NUM2},
 ["支付行：交易金额>0、退款金额=0、净额=交易金额-手续费；退款行：交易金额=0、净额=-退款金额。金额单位元。"])
sheet_table(wb,"账单口径说明",f"{ENTITY} · 账单明细口径",["字段","说明"],[
 ["交易类型","支付=订单收款；退款=退款结算（退款行支付流水号为渠道退款流水号）"],
 ["结算日","渠道约定资金结算日=交易日+T+1~T+3；跨期判定以2026-11-30为界"],
 ["平台订单号","渠道账单回传的内部订单号；缺失时该字段为空"],
 ["结算净额","支付行=交易金额-渠道手续费-退款金额；退款行=-退款金额"],
 ["批次归集","按交易所属周批次归集；退款行按退款发生周归集"]],
 [16,110])
wb.save(os.path.join(ATT,"附件03_渠道账单流水明细.xlsx"))

# ---------- 附件04：内部订单与退款流水 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
ord_rows=[[o["ono"], SITE_NAME[o["site"]], CHAN_NAME[o["chan"]], o["trade"], f2(o["amount"]), o["status"]] for o in ORDERS]
sheet_table(wb,"内部订单流水",f"{ENTITY} · 内部订单流水（2026-11）",
 ["平台订单号","销售阵地","支付通道","交易日","交易金额","订单状态"],
 ord_rows,[20,10,12,12,12,10],{4:DATEFMT,5:NUM2},
 ["内部订单为收款侧事实源；订单状态=已完成（含后续退款订单）。金额单位元。"])
ref_rows=[[r["rid"], r["ono"], SITE_NAME[r["site"]], CHAN_NAME[r["chan"]], r["rdate"], f2(r["amount"]), r["status"]] for r in REFUNDS]
sheet_table(wb,"内部退款流水",f"{ENTITY} · 内部退款流水（2026-11）",
 ["退款流水号","平台订单号","销售阵地","支付通道","退款日","退款金额","退款状态"],
 ref_rows,[14,20,10,12,12,12,10],{5:DATEFMT,6:NUM2},
 ["每笔订单至多一笔退款；退款日为退款发生日，退款金额≤原订单金额。"])
sheet_table(wb,"内部口径说明",f"{ENTITY} · 内部流水口径",["项目","说明"],[
 ["平台订单号","内部订单唯一键；渠道账单以该键回传匹配"],
 ["订单状态","已完成=收款完成；退款以退款流水单独体现"],
 ["退款流水号","内部退款唯一键；与渠道退款行按平台订单号匹配"],
 ["内部应计净额","支付=订单金额-合同费；退款=-退款金额（对账底稿计算口径）"]],
 [16,110])
wb.save(os.path.join(ATT,"附件04_内部订单与退款流水.xlsx"))

# ---------- 附件05：资金到账流水与差错规则 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
arr_rows=[[a["aid"], a["bid"], SITE_NAME[a["site"]], CHAN_NAME[a["chan"]], a["adate"], f2(a["amt"]), a["bank"], f2(a["exp"])] for a in ARRIVALS]
sheet_table(wb,"资金到账流水",f"{ENTITY} · 资金到账流水（逐批次）",
 ["到账流水号","账单批次号","销售阵地","支付通道","到账日","到账金额","银行流水号","应结算净额(11月内)"],
 arr_rows,[12,22,10,12,12,12,20,18],{5:DATEFMT,6:NUM2,8:NUM2},
 ["到账金额=银行实际到账；应结算净额=批次净额中结算日≤2026-11-30部分；跨期部分下期到账。金额单位元。"])
DIFF_RULES=[
 ["账单缺失","重新获取渠道账单文件；仍缺失则按内部订单口径暂估入账并挂账核查","渠道运营专员","3个工作日","高"],
 ["内部订单缺失","核对内部订单系统与渠道账单差异；确认是否渠道多记或内部漏单","结算会计","5个工作日","高"],
 ["金额不一致","逐笔核对交易金额/退款金额；确认汇率、优惠、税费差异后调整","结算会计","5个工作日","高"],
 ["费率错误","核对合同费率版本与渠道费率政策；多退少补手续费","结算会计","5个工作日","中"],
 ["重复入账","确认渠道侧重复推送或我方重复入账；冲正重复记录","出纳主管","2个工作日","高"],
 ["跨期差异","调整结算周期归属；跨期净额转入下期对账范围","资金管理员","月末前","中"],
 ["批次未获取","联系渠道重新导出账单文件；补齐后重跑完整性核验","渠道运营专员","3个工作日","高"],
 ["控制数不符","重新下载账单文件复核控制数；不符则退回渠道","渠道运营专员","3个工作日","高"],
 ["到账差异","核对银行流水与结算明细；查明手续费代扣/汇率差异","资金管理员","5个工作日","高"],
]
sheet_table(wb,"差错处理规则矩阵",f"{ENTITY} · 差异类型差错处理规则",["差异类型","处理建议","责任岗位","时限","优先级"],
 DIFF_RULES,[16,72,16,14,10])
sheet_table(wb,"到账与核验口径",f"{ENTITY} · 到账核对口径",["项目","口径","说明"],[
 ["到账基准","到账金额与批次净额中结算日≤2026-11-30部分核对","跨期净额不计入11月到账"],
 ["到账差异","|到账金额-应结算净额|>0.005元判定差异","逐批次核对"],
 ["完整性核验","声明控制数 vs 账单明细合计","笔数/净额均须一致"],
 ["字段完整性","必填字段缺失记录单独列示","平台订单号缺失影响匹配"],
 ["差错输出","按差异类型×支付通道归集，输出处理建议与责任岗位","月末对账底稿"]],
 [18,56,60])
wb.save(os.path.join(ATT,"附件05_资金到账流水与差错规则.xlsx"))
print("attachments saved")
# ==================== PART3: deliverable ====================
N_ORD, N_REF, N_ARR, N_MATCH = len(ORDERS), len(REFUNDS), len(ARRIVALS), len(MATCH)
M0, M1 = 4, 3 + N_MATCH                       # 逐笔匹配数据行 4..353
# 对账说明快照行位
ORD_H, ORD_D0 = 13, 14
ORD_D1 = ORD_D0 + N_ORD - 1                    # 324
REF_H = ORD_D1 + 2; REF_D0 = REF_H + 1; REF_D1 = REF_D0 + N_REF - 1   # 326,327,349
ARR_H = REF_D1 + 2; ARR_D0 = ARR_H + 1; ARR_D1 = ARR_D0 + N_ARR - 1   # 351,352,415
SN = "'对账说明'"; OV = "'对账结论总览'"; MT = "'逐笔对账匹配'"
DK = "'差异分类定位'"; IH = "'账单完整性核验'"; SM = "'渠道净额汇总'"
FEE_TAB = f"{SN}!$A$6:$B$10"
ORD_A = f"{SN}!$A${ORD_D0}:$A${ORD_D1}"; ORD_E = f"{SN}!$E${ORD_D0}:$E${ORD_D1}"
REF_A = f"{SN}!$A${REF_D0}:$A${REF_D1}"; REF_F = f"{SN}!$F${REF_D0}:$F${REF_D1}"
ARR_A = f"{SN}!$A${ARR_D0}:$A${ARR_D1}"; ARR_B = f"{SN}!$B${ARR_D0}:$B${ARR_D1}"
ARR_F = f"{SN}!$F${ARR_D0}:$F${ARR_D1}"
CUT = f"{OV}!$B$5"
# 匹配表列区间
MC = {c: f"{MT}!${c}${M0}:${c}${M1}" for c in "BCDEFGHIJKLMNOPQRSTUVWXY"}
# 差异定位行位（稍后生成后回填）

# 差异记录清单（交易层逐笔 + 结算/文件层），供差异定位/建议/总览引用
_dup_onos={g[1] if isinstance(g,tuple) else g for g in DUP_GROUPS}
for m in MATCH:
    m["dup_src"]=bool(m["src"]=="账单" and not m["dup"] and m["ono"] in _dup_onos)

def remark_of(m):
    t=m["dtype"]
    if t=="账单缺失":
        if m.get("unbilled_refund"): return "内部退款无对应账单退款行"
        if m.get("order") and (m["order"]["site"],m["order"]["chan"],m["order"]["week"])==MISSING_BATCH:
            return "内部订单无对应账单行（所属批次DY-DYP-202611-W2未获取）"
        return "内部订单无对应账单行"
    if t=="内部订单缺失":
        return "平台订单号缺失，无法匹配内部记录" if m.get("blank") else "账单存在记录但内部无对应订单/退款"
    if t=="重复入账": return "同一平台订单号账单行重复，追加行重复入账"
    if t=="金额不一致":
        if m.get("net_bad"): return "账单净额与交易-费-退勾稽不符"
        return ("退款金额与内部退款不符" if m["typ"]=="退款" else "交易金额与内部订单不符")+f"，差额{m['amt_gap']}"
    if t=="费率错误": return f"渠道手续费与合同费率核算不符，费率差{float(m['fee_gap']):.2f}"
    if t=="跨期差异": return f"结算日{m['sdate'].isoformat()}跨期，计入下期到账"
    if m.get("dup_src"): return "存在重复入账副本，详见差异定位"
    return ""

RULE_BY_TYPE={r[0]:(r[1],r[2],r[3],r[4]) for r in DIFF_RULES}
TYPE_DESC={"账单缺失":"内部有订单/退款记录但渠道账单无对应行，或账单批次文件未获取",
 "内部订单缺失":"渠道账单存在记录但内部订单/退款系统无对应记录",
 "金额不一致":"渠道账单金额/退款金额/净额与内部记录或自身勾稽不符",
 "费率错误":"渠道手续费与合同费率核算结果不符",
 "重复入账":"同一平台订单号账单行重复出现，追加行重复入账",
 "跨期差异":"结算日跨越2026-11-30，净额计入下期到账范围"}
DIFF_SUGGEST={"批次未获取":"联系渠道重新导出账单文件；补齐后重跑完整性核验",
 "控制数不符":"重新下载账单文件复核控制数；不符则退回渠道",
 "到账差异":"核对银行流水与结算明细；查明手续费代扣/汇率差异"}
DIFF_RECORDS=[]
for i,m in enumerate(MATCH):
    if m["dtype"]=="无差异": continue
    sug,owner,dl,pri = RULE_BY_TYPE.get(m["dtype"],("","","",""))
    DIFF_RECORDS.append(dict(layer="交易",dtype=m["dtype"],midx=i,m=m,bid=m["bid"],
        site=m["site"],chan=m["chan"],ref=m["ono"] or m["serial"],tdate=m["tdate"],sdate=m["sdate"],
        note=remark_of(m),sug=sug,owner=owner,dl=dl,pri=pri))
for s in SETTLE_DIFFS:
    stype = "批次未获取" if s["ref"]=="批次未获取" else ("控制数不符" if s["ref"]=="净额控制数不符" else "到账差异")
    DIFF_RECORDS.append(dict(layer=s["layer"],dtype=stype,midx=None,m=None,bid=s["bid"],
        site=s["site"],chan=s["chan"],ref=s["ref"],tdate=None,sdate=None,
        note=s["note"],sug=DIFF_SUGGEST[stype],owner="渠道运营专员" if stype!="到账差异" else "资金管理员",
        dl="3个工作日" if stype!="到账差异" else "5个工作日",pri="高"))
N_DIFF=len(DIFF_RECORDS)
N_SETTLE_TXN=sum(1 for d in DIFF_RECORDS if d["layer"]=="交易")
N_SETTLE_FIL=sum(1 for d in DIFF_RECORDS if d["layer"]!="交易")

wb=openpyxl.Workbook(); ws=wb.active; ws.title="对账结论总览"
ws.cell(1,1,f"{ENTITY} · 2026年11月支付对账底稿（结论总览）").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",date(2026,11,30),DATEFMT),(4,"对账期间","2026-11-01~2026-11-30",None),
 (5,"跨期判定截止日",date(2026,11,30),DATEFMT),(6,"金额一致容差",0.005,INTG),(7,"费率核对容差",0.01,NUM2),
 (8,"销售阵地数",5,INT),(9,"支付通道数",5,INT),(10,"在营阵地×通道组合数",16,INT),
 (11,"应获取账单批次数",64,INT),(12,"所属行业","零售电商",None),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
N_BATCH=len(BATCHES); N_OBT=sum(1 for b in BATCHES.values() if b["obtained"])
CNT_T={t:CNT_DTYPE.get(t,0) for t in DIFF_TYPES}; CNT_T["无差异"]=CNT_DTYPE.get("无差异",0)
CROSS_NET=money(sum((m['net'] for m in MATCH if m['cross']),D('0.00')))
ARR_GAP_ROWS=[d for d in DIFF_RECORDS if d["dtype"]=="到账差异"]
# 结算层差异的净差贡献：批次未获取=到账金额、控制数不符=声明-明细、到账差异=到账-应结算
for d in DIFF_RECORDS:
    if d["layer"]=="交易": continue
    s=next(x for x in SETTLE_DIFFS if x["ref"]==d["ref"] or (x["bid"]==d["bid"] and x["ref"]==d["ref"]))
    d["contrib"]=s["gap"]; d["chan_net"]=s["chan_amt"]; d["int_net"]=s["int_amt"]
for d in DIFF_RECORDS:
    if d["layer"]=="交易":
        d["contrib"]=d["m"]["contrib"]; d["chan_net"]=d["m"]["net"]; d["int_net"]=d["m"]["q_net"]
ARR_GAP_TOT=sum((d["contrib"] for d in ARR_GAP_ROWS),D("0.00"))

put(ws,14,1,"一、账单获取与完整性",bold=True); ws.merge_cells("A14:C14")
put(ws,15,1,"项目",bold=True,fill=HDR); put(ws,15,2,"结果",bold=True,fill=HDR); put(ws,15,3,"口径说明",bold=True,fill=HDR)
ov=[
 (16,"应获取账单批次数",(f"=COUNTA({IH}!$A$4:$A${3+N_BATCH})",N_BATCH),"16组合×4周=64"),
 (17,"已获取批次数",(f'=COUNTIF({IH}!$F$4:$F${3+N_BATCH},"已获取")',N_OBT),"账单文件已下载"),
 (18,"未获取批次数",(f'=COUNTIF({IH}!$F$4:$F${3+N_BATCH},"未获取")',N_BATCH-N_OBT),"文件缺失待补取"),
 (19,"批次文件获取率",("=B17/B16",N_OBT/N_BATCH),"已获取/应获取"),
 (20,"账单流水总笔数",(f'=COUNTIF({MT}!$B${M0}:$B${M1},"账单")',N_BILL),"支付+退款行合计"),
 (21,"其中支付笔数",(f'=COUNTIFS({MT}!$B${M0}:$B${M1},"账单",{MT}!$F${M0}:$F${M1},"支付")',N_PAY_BILL),"渠道支付行"),
 (22,"其中退款笔数",(f'=COUNTIFS({MT}!$B${M0}:$B${M1},"账单",{MT}!$F${M0}:$F${M1},"退款")',N_REF_BILL),"渠道退款行"),
 (23,"内部订单总数",(f"=COUNTA({ORD_A})",N_ORD),"内部订单流水"),
 (24,"内部退款总数",(f"=COUNTA({REF_A})",N_REF),"内部退款流水"),
 (25,"逐笔匹配总行数",(f"=COUNTA({MT}!$A${M0}:$A${M1})",N_MATCH),"账单行+内部孤儿行"),
 (26,"内部未匹配行数",(f'=COUNTIF({MT}!$B${M0}:$B${M1},"内部")',N_INT),"账单缺失侧"),
]
put(ws,27,1,"二、差异分布",bold=True); ws.merge_cells("A27:C27")
diff_rows=[
 (28,"账单缺失",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"账单缺失")',CNT_T["账单缺失"]),"内部有记录账单无/批次未获取"),
 (29,"内部订单缺失",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"内部订单缺失")',CNT_T["内部订单缺失"]),"账单有记录内部无"),
 (30,"金额不一致",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"金额不一致")',CNT_T["金额不一致"]),"交易/退款/净额勾稽"),
 (31,"费率错误",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"费率错误")',CNT_T["费率错误"]),"手续费与合同费率不符"),
 (32,"重复入账",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"重复入账")',CNT_T["重复入账"]),"同一流水号多行"),
 (33,"跨期差异",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"跨期差异")',CNT_T["跨期差异"]),"结算日跨2026-11-30"),
 (34,"无差异",(f'=COUNTIF({MT}!$T${M0}:$T${M1},"无差异")',CNT_T["无差异"]),"匹配一致"),
 (35,"交易层差异合计",("=SUM(B28:B33)",sum(CNT_T[t] for t in DIFF_TYPES)),"六类差异合计"),
 (36,"结算/文件层差异数",(f'=COUNTIF({DK}!$B$4:$B${3+N_DIFF},"结算")+COUNTIF({DK}!$B$4:$B${3+N_DIFF},"文件")',N_SETTLE_FIL),"未获取+控制数+到账"),
 (37,"差异记录总数",("=B35+B36",sum(CNT_T[t] for t in DIFF_TYPES)+N_SETTLE_FIL),"交易层+结算层"),
]
put(ws,38,1,"三、净额与结算",bold=True); ws.merge_cells("A38:C38")
ov3=[
 (39,"账单净额合计",(f'=SUMIFS({MT}!$N${M0}:$N${M1},{MT}!$B${M0}:$B${M1},"账单")',float(BILL_NET)),"渠道账单净额"),
 (40,"内部应计净额合计",(f"=SUM({MT}!$Q${M0}:$Q${M1})",float(INT_NET)),"内部订单/退款净额"),
 (41,"净差合计（账单-内部）",(f"=SUM({MT}!$U${M0}:$U${M1})",float(NET_GAP)),"净差贡献合计"),
 (42,"跨期未到账净额",(f"=SUMIFS({MT}!$N${M0}:$N${M1},{MT}!$X${M0}:$X${M1},1)",float(CROSS_NET)),"结算日>11-30部分"),
 (43,"批次未获取数",(f'=COUNTIF({DK}!$C$4:$C${3+N_DIFF},"批次未获取")',1),"账单文件缺失"),
 (44,"控制数不符批次数",(f'=COUNTIF({DK}!$C$4:$C${3+N_DIFF},"控制数不符")',1),"文件完整性异常"),
 (45,"到账差异笔数",(f'=COUNTIF({DK}!$C$4:$C${3+N_DIFF},"到账差异")',len(ARR_GAP_ROWS)),"逐批到账核对"),
 (46,"到账差异金额合计",(f'=SUMIFS({DK}!$L$4:$L${3+N_DIFF},{DK}!$C$4:$C${3+N_DIFF},"到账差异")',float(ARR_GAP_TOT)),"到账-应结算净额"),
 (47,"字段缺失记录数",(f"=COUNTA({MT}!$A${M0}:$A${M1})-COUNTA({MT}!$J${M0}:$J${M1})",1),"平台订单号缺失"),
 (48,"净额勾稽异常数",(f"=COUNTIF({MT}!$Y${M0}:$Y${M1},1)",1),"净额与字段不符"),
]
for row,name,fml,src in ov+diff_rows+ov3:
    put(ws,row,1,name); put(ws,row,2,fml); put(ws,row,3,src)
autowidth(ws,[30,16,56]); wrap_all(ws,1); ws.freeze_panes="A16"

# 账单完整性核验
ws=wb.create_sheet("账单完整性核验")
ws.cell(1,1,f"{ENTITY} · 账单批次完整性核验（64批）").font=TF; ws.merge_cells("A1:P1")
ih=["批次号","销售阵地","支付通道","账期起","账期止","获取状态","获取时间","声明笔数","实际笔数","笔数差","声明净额","实际净额","净额差","文件控制数","完整性结论","备注"]
for j,h in enumerate(ih,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
batch_list=sorted(BATCHES.values(),key=lambda b:(COMBOS.index((b["site"],b["chan"])),WEEKS.index(next(w for w in WEEKS if w[0]==b["week"]))))
for i,bt in enumerate(batch_list):
    row=4+i; c=bt["ctrl"]
    vals=[bt["id"],SITE_NAME[bt["site"]],CHAN_NAME[bt["chan"]],bt["wstart"],bt["wend"],
          "已获取" if bt["obtained"] else "未获取",
          (bt["wend"]+timedelta(days=1)).isoformat() if bt["obtained"] else "—",
          c["cnt"],
          (f"=COUNTIFS({MC['C']},$A{row},{MC['B']},\"账单\")",len(batch_detail(bt["id"]))),
          (f"=I{row}-H{row}",len(batch_detail(bt["id"]))-c["cnt"]),
          f2(c["net"]),
          (f"=SUMIFS({MC['N']},{MC['C']},$A{row})",float(sum((b['net'] for b in batch_detail(bt['id'])),D('0.00')))),
          (f"=ROUND(L{row}-K{row},2)",float(money(sum((b['net'] for b in batch_detail(bt['id'])),D('0.00')))-c['net'])),
          bt["fctrl"],
          (f'=IF(F{row}="未获取","待补取",IF(AND(ABS(J{row})<0.5,ABS(M{row})<0.005),"通过","异常"))',
           "待补取" if not bt["obtained"] else ("异常" if bt["id"]==CTRL_BAD_ID else "通过")),
          "净额控制数不符，需重新获取" if bt["id"]==CTRL_BAD_ID else ("账单文件未获取" if not bt["obtained"] else "")]
    fmts={4:DATEFMT,5:DATEFMT,8:INT,9:INT,10:INT,11:NUM2,12:NUM2,13:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
# 批次连续性块
r0=4+N_BATCH+2
put(ws,r0,1,"批次连续性核验（阵地×通道，应有4周批次）",bold=True); ws.merge_cells(start_row=r0,start_column=1,end_row=r0,end_column=6)
for j,h in enumerate(["销售阵地","支付通道","应有批次数","台账批次数","连续性结论","说明"],1): put(ws,r0+1,j,h,bold=True,fill=HDR)
for i,(sc,cc) in enumerate(COMBOS):
    row=r0+2+i
    vals=[SITE_NAME[sc],CHAN_NAME[cc],4,
          (f"=COUNTIFS({IH}!$B$4:$B${3+N_BATCH},$A{row},{IH}!$C$4:$C${3+N_BATCH},$B{row})",4),
          (f"=IF(D{row}=C{row},\"连续\",\"断档\")","连续"),"W1~W4四周批次在册"]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
ws.cell(r0+19,1,"说明：台账批次连续性=渠道门户批次登记齐全；账单文件获取完整性见上表获取状态列（63/64已获取）。").font=NF
ws.merge_cells(start_row=r0+19,start_column=1,end_row=r0+19,end_column=8)
autowidth(ws,[22,10,12,12,12,10,14,10,10,10,14,14,12,16,12,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 逐笔对账匹配
ws=wb.create_sheet("逐笔对账匹配")
ws.cell(1,1,f"{ENTITY} · 逐笔交易对账匹配（账单行+内部未匹配行）").font=TF; ws.merge_cells("A1:Y1")
mh=["序号","来源","账单批次号","销售阵地","支付通道","交易类型","交易日","结算日","支付流水号","平台订单号",
    "交易金额","渠道手续费","退款金额","账单结算净额","内部订单金额","内部退款金额","内部应计净额",
    "金额差","费率差","差异类型","净差贡献","备注","复核标记","跨期标记","净额勾稽异常"]
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,m in enumerate(MATCH):
    row=M0+i
    is_bill=m["src"]=="账单"
    vals=[i+1,m["src"],m["bid"] if is_bill else "—",SITE_NAME[m["site"]],CHAN_NAME[m["chan"]],m["typ"],
          m["tdate"],m["sdate"] if is_bill else None,
          m["serial"] if is_bill else "—",m["ono"] if m["ono"] else None,
          f2(m["tamt"]),f2(m["fee"]),f2(m["ramt"]),f2(m["net"]),
          (f"=SUMIF({ORD_A},$J{row},{ORD_E})",float(m["i_amt"])),
          (f"=SUMIF({REF_A},$J{row},{REF_F})",float(m["i_ref"])),
          (f'=IF(W{row}=1,0,IF(F{row}="退款",-P{row},O{row}-ROUND(O{row}*VLOOKUP(E{row},{FEE_TAB},2,FALSE),2)))',float(m["q_net"])),
          (f'=IF(F{row}="退款",ABS(M{row}-P{row}),ABS(K{row}-O{row}))',float(m["amt_gap"])),
          (f'=IF(F{row}="支付",ABS(L{row}-ROUND(K{row}*VLOOKUP(E{row},{FEE_TAB},2,FALSE),2)),0)',float(m["fee_gap"])),
          (f'=IF(B{row}="内部","账单缺失",IF(F{row}="退款",IF(W{row}=1,"重复入账",IF(P{row}=0,"内部订单缺失",IF(OR(ABS(M{row}-P{row})>0.005,Y{row}=1),"金额不一致",IF(X{row}=1,"跨期差异","无差异")))),IF(W{row}=1,"重复入账",IF(O{row}=0,"内部订单缺失",IF(OR(ABS(K{row}-O{row})>0.005,Y{row}=1),"金额不一致",IF(S{row}>0.01,"费率错误",IF(X{row}=1,"跨期差异","无差异")))))))',m["dtype"]),
          (f"=N{row}-Q{row}",float(m["contrib"])),
          remark_of(m),1 if m["dup"] else 0,
          (f"=IF(H{row}>{CUT},1,0)",1 if m["cross"] else 0) if is_bill else 0,
          (f"=IF(ABS(N{row}-(K{row}-L{row}-M{row}))>0.005,1,0)",1 if m["net_gap"]>AMT_TOL else 0)]
    fmts={7:DATEFMT,8:DATEFMT,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,21:NUM2,23:INT,24:INT,25:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(M1+2,1,"口径：来源=账单为渠道账单行，=内部为内部有记录账单无（账单缺失）；"
        "内部应计净额对重复追加行按0计（内部净额只计一次）；跨期标记=结算日>2026-11-30；"
        "净额勾稽异常=账单净额与交易-费-退偏差>0.005元。金额单位元。").font=NF
ws.merge_cells(start_row=M1+2,start_column=1,end_row=M1+2,end_column=12)
# 合计与勾稽校验
tr=M1+4
put(ws,tr,1,"合计",bold=True)
for col,(fml,exp),fmt in [
  (2,(f'=COUNTIF($B${M0}:$B${M1},"账单")',N_BILL),INT),
  (3,(f'=COUNTIF($B${M0}:$B${M1},"内部")',N_INT),INT),
  (14,(f'=SUMIF($B${M0}:$B${M1},"账单",$N${M0}:$N${M1})',float(BILL_NET)),NUM2),
  (17,(f'=SUM($Q${M0}:$Q${M1})',float(INT_NET)),NUM2),
  (21,(f'=SUM($U${M0}:$U${M1})',float(NET_GAP)),NUM2),
  (24,(f'=SUMIFS($N${M0}:$N${M1},$X${M0}:$X${M1},1)',float(CROSS_NET)),NUM2)]:
    put(ws,tr,col,(fml,exp),fmt=fmt,bold=True)
put(ws,tr+1,1,"勾稽校验",bold=True)
put(ws,tr+1,2,(f'=IF(ABS(SUM($U${M0}:$U${M1})-(SUMIF($B${M0}:$B${M1},"账单",$N${M0}:$N${M1})-SUM($Q${M0}:$Q${M1})))<0.005,"通过","失败")',"通过"))
put(ws,tr+1,3,(f'=IF(SUM($W${M0}:$W${M1})={sum(1 for m in MATCH if m["dup"])},"通过","失败")',"通过"))
put(ws,tr+1,4,(f'=IF(COUNTIF($X${M0}:$X${M1},1)={sum(1 for m in MATCH if m["cross"])},"通过","失败")',"通过"))
autowidth(ws,[6,8,20,10,10,10,12,12,26,20,11,11,11,12,12,12,12,10,10,10,11,40,8,8,10]); wrap_all(ws,1); ws.freeze_panes="A4"
print("part3a done")
# 差异分类定位
ws=wb.create_sheet("差异分类定位")
ws.cell(1,1,f"{ENTITY} · 差异分类定位（交易层+结算/文件层）").font=TF; ws.merge_cells("A1:Q1")
dh=["差异ID","层级","差异类型","销售阵地","支付通道","账单批次号","关联单号","交易日","结算日",
    "渠道侧净额","内部侧净额","净差贡献","差异说明","处理建议","责任岗位","时限","优先级"]
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
DK0=4; DK1=DK0+N_DIFF-1
for i,d in enumerate(DIFF_RECORDS):
    row=DK0+i
    if d["layer"]=="交易":
        mr=M0+d["midx"]
        cn,inn,cb=(f"={MT}!N{mr}",f"={MT}!Q{mr}",f"={MT}!U{mr}")
        cn_v,inn_v,cb_v=float(d["chan_net"]),float(d["int_net"]),float(d["contrib"])
        tdate,sdate=d["tdate"],d["sdate"]
        ref=d["ref"] or "—"
    else:
        cn,inn,cb=(f2(d["chan_net"]),f2(d["int_net"]),f2(d["contrib"]))
        cn_v,inn_v,cb_v=float(d["chan_net"]),float(d["int_net"]),float(d["contrib"])
        tdate=sdate=None; ref=d["ref"]
    vals=[f"D{i+1:03d}",d["layer"],d["dtype"],SITE_NAME[d["site"]],CHAN_NAME[d["chan"]],d["bid"],ref,
          tdate,sdate,
          (cn,cn_v) if d["layer"]=="交易" else cn_v,
          (inn,inn_v) if d["layer"]=="交易" else inn_v,
          (cb,cb_v) if d["layer"]=="交易" else cb_v,
          TYPE_DESC.get(d["dtype"],d["note"]) if d["layer"]=="交易" else d["note"],
          d["sug"],d["owner"],d["dl"],d["pri"]]
    fmts={8:DATEFMT,9:DATEFMT,10:NUM2,11:NUM2,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,DK1+2,1,"层级=交易为逐笔匹配差异；层级=结算/文件为批次级差异（未获取、控制数不符、到账差异）。"
    "渠道侧净额/内部侧净额/净差贡献对交易层行引用逐笔匹配表公式列。金额单位元。").font=NF
ws.merge_cells(start_row=DK1+2,start_column=1,end_row=DK1+2,end_column=10)
autowidth(ws,[9,8,12,10,10,20,20,12,12,12,12,11,44,44,14,12,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# 渠道净额汇总
ws=wb.create_sheet("渠道净额汇总")
ws.cell(1,1,f"{ENTITY} · 渠道净额汇总与净差分解（2026-11）").font=TF; ws.merge_cells("A1:M1")
put(ws,3,1,"一、按支付通道汇总",bold=True); ws.merge_cells("A3:M3")
ch_h=["支付通道","覆盖阵地数","在营组合数","账单笔数","交易金额","手续费","退款金额","账单净额","内部应计净额","净差","跨期未到账净额","到账差异笔数","到账差异金额"]
for j,h in enumerate(ch_h,1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=30
DKR=lambda col: f"{DK}!${col}${DK0}:${col}${DK1}"
chan_rows=[]
for cc in [c[0] for c in CHANNELS]:
    cname=CHAN_NAME[cc]
    sites=sum(1 for c in COMBOS if c[1]==cc); combos=sum(1 for c in COMBOS if c[1]==cc)
    det=[m for m in MATCH if m["src"]=="账单" and m["chan"]==cc]
    chan_rows.append([cname,sites,combos,len(det),
        f2(sum((m["tamt"] for m in det),D("0.00"))),f2(sum((m["fee"] for m in det),D("0.00"))),
        f2(sum((m["ramt"] for m in det),D("0.00"))),f2(sum((m["net"] for m in det),D("0.00"))),
        f2(sum((m["q_net"] for m in MATCH if m["chan"]==cc),D("0.00"))),
        f2(sum((m["contrib"] for m in MATCH if m["chan"]==cc),D("0.00"))),
        f2(sum((m["net"] for m in MATCH if m["chan"]==cc and m["cross"]),D("0.00"))),
        sum(1 for d in DIFF_RECORDS if d["dtype"]=="到账差异" and d["chan"]==cc),
        f2(sum((d["contrib"] for d in DIFF_RECORDS if d["dtype"]=="到账差异" and d["chan"]==cc),D("0.00")))])
for i,row in enumerate(chan_rows):
    r=5+i; cname=row[0]
    vals=[cname,row[1],row[2],
      (f'=COUNTIFS({MC["B"]},"账单",{MC["E"]},$A{r})',row[3]),
      (f"=SUMIFS({MC['K']},{MC['E']},$A{r})",row[4]),
      (f"=SUMIFS({MC['L']},{MC['E']},$A{r})",row[5]),
      (f"=SUMIFS({MC['M']},{MC['E']},$A{r})",row[6]),
      (f"=SUMIFS({MC['N']},{MC['E']},$A{r})",row[7]),
      (f"=SUMIFS({MC['Q']},{MC['E']},$A{r})",row[8]),
      (f"=SUMIFS({MC['U']},{MC['E']},$A{r})",row[9]),
      (f"=SUMIFS({MC['N']},{MC['E']},$A{r},{MC['X']},1)",row[10]),
      (f'=COUNTIFS({DKR("E")},$A{r},{DKR("C")},"到账差异")',row[11]),
      (f'=SUMIFS({DKR("L")},{DKR("E")},$A{r},{DKR("C")},"到账差异")',row[12])]
    fmts={4:INT,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
# 合计行
tr=10
put(ws,tr,1,"合计",bold=True)
for ci,col in enumerate("DEFGHIJKLM"):
    L=get_column_letter(4+ci)
    ridx=ord(col)-65   # chan_rows列: D笔数=3,E金额=4,...,M到账差异金额=12
    ev=sum((row[ridx] for row in chan_rows),0)
    put(ws,tr,4+ci,(f"=SUM({L}5:{L}9)",float(ev)),fmt=INT if col=="D" else NUM2,bold=True)
put(ws,tr,2,("=SUM(B5:B9)",sum(r[1] for r in chan_rows)),fmt=INT,bold=True)
put(ws,tr,3,("=SUM(C5:C9)",sum(r[2] for r in chan_rows)),fmt=INT,bold=True)
# 净差分解矩阵
r0=12
put(ws,r0,1,"二、净差分解矩阵（净差贡献按差异类型×支付通道）",bold=True); ws.merge_cells(start_row=r0,start_column=1,end_row=r0,end_column=7)
for j,h in enumerate(["差异类型"]+[CHAN_NAME[c[0]] for c in CHANNELS]+["合计"],1): put(ws,r0+1,j,h,bold=True,fill=HDR)
ws.row_dimensions[r0+1].height=30
for ti,t in enumerate(DIFF_TYPES):
    row=r0+2+ti
    put(ws,row,1,t)
    for ci,cc in enumerate([c[0] for c in CHANNELS]):
        cname=CHAN_NAME[cc]
        ev=sum((m["contrib"] for m in MATCH if m["dtype"]==t and m["chan"]==cc),D("0.00"))
        put(ws,row,2+ci,(f"=SUMIFS({MC['U']},{MC['E']},{SM}!${get_column_letter(2+ci)}${r0+1},{MC['T']},$A{row})",float(ev)),fmt=NUM2)
    put(ws,row,7,(f"=SUM(B{row}:F{row})",float(sum((m['contrib'] for m in MATCH if m['dtype']==t),D('0.00')))),fmt=NUM2,bold=True)
# 分解合计行
row=r0+8
put(ws,row,1,"合计",bold=True)
for ci in range(6):
    col=get_column_letter(2+ci)
    if ci<5:
        cc=[c[0] for c in CHANNELS][ci]
        ev=sum((m['contrib'] for m in MATCH if m['chan']==cc and m['dtype']!='无差异'),D('0.00'))
    else:
        ev=sum((m['contrib'] for m in MATCH if m['dtype']!='无差异'),D('0.00'))
    put(ws,row,2+ci,(f"=SUM({col}{r0+2}:{col}{r0+7})",float(ev)),fmt=NUM2,bold=True)
# 按阵地汇总
r1=r0+10
put(ws,r1,1,"三、按销售阵地汇总",bold=True); ws.merge_cells(start_row=r1,start_column=1,end_row=r1,end_column=7)
for j,h in enumerate(["销售阵地","在营组合数","账单笔数","账单净额","内部应计净额","净差","跨期未到账净额"],1): put(ws,r1+1,j,h,bold=True,fill=HDR)
for i,s in enumerate(SITES):
    row=r1+2+i; sc,cn=s
    combos=[c for c in COMBOS if c[0]==sc]
    det=[m for m in MATCH if m["src"]=="账单" and m["site"]==sc]
    vals=[cn,len(combos),
      (f'=COUNTIFS({MC["B"]},"账单",{MC["D"]},$A{row})',len(det)),
      (f"=SUMIFS({MC['N']},{MC['D']},$A{row})",f2(sum((m['net'] for m in det),D('0.00')))),
      (f"=SUMIFS({MC['Q']},{MC['D']},$A{row})",f2(sum((m['q_net'] for m in MATCH if m['site']==sc),D('0.00')))),
      (f"=SUMIFS({MC['U']},{MC['D']},$A{row})",f2(sum((m['contrib'] for m in MATCH if m['site']==sc),D('0.00')))),
      (f"=SUMIFS({MC['N']},{MC['D']},$A{row},{MC['X']},1)",f2(sum((m['net'] for m in MATCH if m['site']==sc and m['cross']),D('0.00'))))]
    fmts={2:INT,3:INT,4:NUM2,5:NUM2,6:NUM2,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
row=r1+7
put(ws,row,1,"合计",bold=True)
site_tot_net=sum((m['net'] for m in MATCH if m['src']=='账单'),D('0.00'))
for col,ev,fmt in [("C",N_BILL,INT),("D",float(site_tot_net),NUM2),("E",float(INT_NET),NUM2),("F",float(NET_GAP),NUM2),("G",float(CROSS_NET),NUM2)]:
    L=get_column_letter(ord(col)-64)
    put(ws,row,ord(col)-64,(f"=SUM({L}{r1+2}:{L}{r1+6})",float(ev)),fmt=fmt,bold=True)
put(ws,row,2,("=SUM(B{}:B{})".format(r1+2,r1+6),len(COMBOS)),fmt=INT,bold=True)
# 阵地×通道矩阵
r2=r1+9
put(ws,r2,1,"四、阵地×通道矩阵",bold=True); ws.merge_cells(start_row=r2,start_column=1,end_row=r2,end_column=5)
for j,h in enumerate(["销售阵地","支付通道","账单笔数","账单净额","净差"],1): put(ws,r2+1,j,h,bold=True,fill=HDR)
for i,(sc,cc) in enumerate(COMBOS):
    row=r2+2+i
    det=[m for m in MATCH if m["src"]=="账单" and m["site"]==sc and m["chan"]==cc]
    vals=[SITE_NAME[sc],CHAN_NAME[cc],
      (f'=COUNTIFS({MC["B"]},"账单",{MC["D"]},$A{row},{MC["E"]},$B{row})',len(det)),
      (f"=SUMIFS({MC['N']},{MC['D']},$A{row},{MC['E']},$B{row})",f2(sum((m['net'] for m in det),D('0.00')))),
      (f"=SUMIFS({MC['U']},{MC['D']},$A{row},{MC['E']},$B{row})",f2(sum((m['contrib'] for m in MATCH if m['site']==sc and m['chan']==cc),D('0.00'))))]
    fmts={3:INT,4:NUM2,5:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
row=r2+18
put(ws,row,1,"合计",bold=True)
put(ws,row,3,(f"=SUM(C{r2+2}:C{r2+17})",N_BILL),fmt=INT,bold=True)
put(ws,row,4,(f"=SUM(D{r2+2}:D{r2+17})",float(BILL_NET)),fmt=NUM2,bold=True)
put(ws,row,5,(f"=SUM(E{r2+2}:E{r2+17})",float(NET_GAP)),fmt=NUM2,bold=True)
autowidth(ws,[14,10,10,10,14,12,14,14,14,12,14,10,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"
print("part3b-1 done")
# 对账说明（公式底稿快照）
ws=wb.create_sheet("对账说明")
ws.cell(1,1,f"{ENTITY} · 对账计算底稿快照").font=TF; ws.merge_cells("A1:G1")
ws.cell(3,1,"本表为复算公式唯一数据源：费率表（行6-10）、内部订单快照（行14-324，311条）、"
        "内部退款快照（行327-349，23条）、资金到账快照（行352-415，64条）。"
        "快照取自内部订单/退款流水、资金到账流水与合同费率，口径见附件01。").font=NF
ws.merge_cells("A3:G3"); ws.row_dimensions[3].height=30
# 费率表
put(ws,5,1,"支付通道",bold=True,fill=HDR); put(ws,5,2,"合同费率",bold=True,fill=HDR)
for i,c in enumerate(CHANNELS):
    put(ws,6+i,1,c[1]); put(ws,6+i,2,float(c[2]),fmt=PCT6)
# 内部订单快照
put(ws,ORD_H,1,"平台订单号",bold=True,fill=HDR); put(ws,ORD_H,2,"销售阵地",bold=True,fill=HDR)
put(ws,ORD_H,3,"支付通道",bold=True,fill=HDR); put(ws,ORD_H,4,"交易日",bold=True,fill=HDR)
put(ws,ORD_H,5,"交易金额",bold=True,fill=HDR); put(ws,ORD_H,6,"订单状态",bold=True,fill=HDR)
put(ws,ORD_H,7,"应计净额",bold=True,fill=HDR)
for i,o in enumerate(ORDERS):
    row=ORD_D0+i
    vals=[o["ono"],SITE_NAME[o["site"]],CHAN_NAME[o["chan"]],o["trade"],f2(o["amount"]),o["status"],f2(order_net(o))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=DATEFMT if j==4 else NUM2 if j in (5,7) else None)
# 内部退款快照
put(ws,REF_H,1,"平台订单号",bold=True,fill=HDR); put(ws,REF_H,2,"退款流水号",bold=True,fill=HDR)
put(ws,REF_H,3,"销售阵地",bold=True,fill=HDR); put(ws,REF_H,4,"支付通道",bold=True,fill=HDR)
put(ws,REF_H,5,"退款日",bold=True,fill=HDR); put(ws,REF_H,6,"退款金额",bold=True,fill=HDR)
put(ws,REF_H,7,"退款状态",bold=True,fill=HDR)
for i,r in enumerate(REFUNDS):
    row=REF_D0+i
    vals=[r["ono"],r["rid"],SITE_NAME[r["site"]],CHAN_NAME[r["chan"]],r["rdate"],f2(r["amount"]),r["status"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=DATEFMT if j==5 else NUM2 if j==6 else None)
# 到账快照
put(ws,ARR_H,1,"账单批次号",bold=True,fill=HDR); put(ws,ARR_H,2,"到账金额",bold=True,fill=HDR)
put(ws,ARR_H,3,"到账日",bold=True,fill=HDR); put(ws,ARR_H,4,"到账流水号",bold=True,fill=HDR)
put(ws,ARR_H,5,"银行流水号",bold=True,fill=HDR); put(ws,ARR_H,6,"应结算净额(11月内)",bold=True,fill=HDR)
for i,a in enumerate(ARRIVALS):
    row=ARR_D0+i
    vals=[a["bid"],f2(a["amt"]),a["adate"],a["aid"],a["bank"],f2(a["exp"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=DATEFMT if j==3 else NUM2 if j in (2,6) else None)
# 口径说明
note_r=ARR_D1+2
for k,n in enumerate([
 "费率口径：合同费率=渠道结算费率，支付行手续费=交易金额×费率（ROUND_HALF_UP 2位）；"
 "跨期判定：结算日>2026-11-30；净额勾稽：净额=交易金额-手续费-退款金额。",
 "订单净额：支付=订单金额-ROUND(订单金额×合同费率,2)；退款=-退款金额；内部净额只计一次。",
 "到账口径：到账金额与批次净额中结算日≤2026-11-30部分核对；跨期净额下期到账。",
 "重复入账：同一平台订单号多行，追加行（复核标记=1）内部应计净额按0计，净差=该行净额。"],note_r):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=7)
autowidth(ws,[20,10,12,12,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A5"

# 差错处理建议
ws=wb.create_sheet("差错处理建议")
ws.cell(1,1,f"{ENTITY} · 差错处理建议（按差异类型×支付通道归集）").font=TF; ws.merge_cells("A1:J1")
sh=["差异类型","支付通道","涉及阵地","涉及笔数","涉及净差","问题描述","处理建议","责任岗位","时限","优先级"]
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
# 交易层：按(类型,通道)归集
groups={}
for d in DIFF_RECORDS:
    if d["layer"]!="交易": continue
    key=(d["dtype"],d["chan"])
    groups.setdefault(key,[]).append(d)
sug_rows=[]
for t in DIFF_TYPES:
    for cc in [c[0] for c in CHANNELS]:
        ds=groups.get((t,cc))
        if not ds: continue
        sites=sorted({d["site"] for d in ds})
        sug,owner,dl,pri=RULE_BY_TYPE[t]
        sug_rows.append([t,CHAN_NAME[cc],"、".join(SITE_NAME[s] for s in sites),
            (f'=COUNTIFS({MT}!$T${M0}:$T${M1},$A{{r}},{MT}!$E${M0}:$E${M1},$B{{r}})',len(ds)),
            (f'=SUMIFS({MT}!$U${M0}:$U${M1},{MT}!$T${M0}:$T${M1},$A{{r}},{MT}!$E${M0}:$E${M1},$B{{r}})',
             float(sum((d["contrib"] for d in ds),D("0.00")))),
            TYPE_DESC[t],sug,owner,dl,pri])
# 结算/文件层3类
for st in ["批次未获取","控制数不符","到账差异"]:
    ds=[d for d in DIFF_RECORDS if d["dtype"]==st]
    if not ds: continue
    sug,owner,dl,pri=("联系渠道重新导出账单文件；补齐后重跑完整性核验","渠道运营专员","3个工作日","高") if st=="批次未获取" else \
               ("重新下载账单文件复核控制数；不符则退回渠道","渠道运营专员","3个工作日","高") if st=="控制数不符" else \
               ("核对银行流水与结算明细；查明手续费代扣/汇率差异","资金管理员","5个工作日","高")
    sug_rows.append([st,"多通道","多阵地",
        (f'=COUNTIF({DK}!$C${DK0}:$C${DK1},$A{{r}})',len(ds)),
        (f'=SUMIFS({DK}!$L${DK0}:$L${DK1},{DK}!$C${DK0}:$C${DK1},$A{{r}})',
         float(sum((d["contrib"] for d in ds),D("0.00")))),
        {"批次未获取":"账单批次文件未获取，到账无法核销","控制数不符":"文件控制数与明细合计不符","到账差异":"到账金额与应结算净额不符"}[st],
        sug,owner,dl,pri])
for i,row in enumerate(sug_rows):
    r=4+i
    vals=[row[0],row[1],row[2],
          (row[3][0].format(r=r),row[3][1]),(row[4][0].format(r=r),row[4][1]),
          row[5],row[6],row[7],row[8],row[9]]
    fmts={4:INT,5:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,4+len(sug_rows)+1,1,"说明：交易层建议按差异类型×支付通道归集（公式=匹配表COUNTIFS/SUMIFS复算）；"
    "结算/文件层建议按差异类型归集（公式=差异定位表COUNTIF/SUMIFS复算）。金额单位元。").font=NF
ws.merge_cells(start_row=4+len(sug_rows)+1,start_column=1,end_row=4+len(sug_rows)+1,end_column=8)
autowidth(ws,[14,12,14,10,12,44,52,14,10,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
DKR2=lambda col: f"{DK}!${col}${DK0}:${col}${DK1}"
stats_rows=[
 ("内部订单总数",(f"=COUNTA({ORD_A})",N_ORD),"内部订单流水"),
 ("内部退款总数",(f"=COUNTA({REF_A})",N_REF),"内部退款流水"),
 ("到账批次数",(f"=COUNTA({ARR_A})",N_ARR),"逐批到账流水"),
 ("完整性核验批次数",(f"=COUNTA({IH}!$A$4:$A${3+N_BATCH})",N_BATCH),"64批"),
 ("已获取批次数",(f'=COUNTIF({IH}!$F$4:$F${3+N_BATCH},"已获取")',N_OBT),"63/64"),
 ("账单流水行数",(f'=COUNTIF({MT}!$B${M0}:$B${M1},"账单")',N_BILL),"支付+退款行"),
 ("逐笔匹配总行数",(f"=COUNTA({MT}!$A${M0}:$A${M1})",N_MATCH),"账单+内部孤儿行"),
 ("交易层差异合计",(f"=COUNTA({MT}!$A${M0}:$A${M1})-COUNTIF({MT}!$T${M0}:$T${M1},\"无差异\")",N_SETTLE_TXN),"六类差异"),
 ("结算/文件层差异数",(f'=COUNTIF({DKR2("B")},"结算")+COUNTIF({DKR2("B")},"文件")',N_SETTLE_FIL),"批次级差异"),
 ("差异定位总行数",(f"=COUNTA({DK}!$A${DK0}:$A${DK1})",N_DIFF),"交易+结算层"),
 ("净差合计勾稽",(f"=ROUND(SUM({MT}!$U${M0}:$U${M1})-{SM}!J10,2)",0.0),"匹配表净差=汇总净差合计，差=0"),
 ("净差分类型合计勾稽",(f"=ROUND({SM}!G{r0+8}-{SM}!J10,2)",0.0),"分解合计=渠道净差合计，差=0"),
 ("批次净额勾稽异常",(f'=COUNTIF({IH}!$O$4:$O${3+N_BATCH},"异常")',1),"控制数不符批次"),
 ("到账差异合计勾稽",(f"=ROUND(SUM({ARR_B})-SUM({ARR_F})-SUMIFS({DKR2('L')},{DKR2('C')},\"到账差异\"),2)",0.0),"到账-应结算=到账差异，差=0"),
 ("跨期未到账净额",(f"=SUMIFS({MT}!$N${M0}:$N${M1},{MT}!$X${M0}:$X${M1},1)",float(CROSS_NET)),"结算日>11-30"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：逐笔净差贡献合计=账单净额-内部应计净额；分类型合计=净差合计；所有差异必须为0。",
 "跨期差异=结算日>2026-11-30的账单行，净额不计入11月到账，单独披露跨期未到账净额。",
 "重复入账追加行（复核标记=1）内部应计净额按0计，净差贡献=该行账单净额。",
 "本底稿基准日2026-11-30；批次未获取、控制数不符、到账差异为结算/文件层差异，单独处理。"]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"月末支付对账底稿.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
per_chan={}
for cc in [c[0] for c in CHANNELS]:
    det=[m for m in MATCH if m["src"]=="账单" and m["chan"]==cc]
    per_chan[CHAN_NAME[cc]]={
      "bill_rows":len(det),
      "pay_rows":sum(1 for m in det if m["typ"]=="支付"),
      "ref_rows":sum(1 for m in det if m["typ"]=="退款"),
      "bill_net":float(money(sum((m["net"] for m in det),D("0.00")))),
      "int_net":float(money(sum((m["q_net"] for m in MATCH if m["chan"]==cc),D("0.00")))),
      "net_gap":float(money(sum((m["contrib"] for m in MATCH if m["chan"]==cc),D("0.00")))),
      "cross_net":float(money(sum((m["net"] for m in MATCH if m["chan"]==cc and m["cross"]),D("0.00"))))}
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"period":PERIOD,"report_date":"2026-11-30",
 "sites":len(SITES),"channels":len(CHANNELS),"combos":len(COMBOS),
 "batches_total":N_BATCH,"batches_obtained":N_OBT,"batches_missing":N_BATCH-N_OBT,
 "orders_total":N_ORD,"orders_billed":N_BILLED_ORD,"orders_unbilled":N_UNBILLED_ORD,
 "refunds_total":N_REFUNDS,"refunds_billed":N_BILLED_REF,"refunds_unbilled":N_UNBILLED_REF,
 "bill_rows":N_BILL,"bill_pay_rows":N_PAY_BILL,"bill_ref_rows":N_REF_BILL,
 "match_rows":N_MATCH,"internal_rows":N_INT,
 "diff_types":{t:CNT_T[t] for t in DIFF_TYPES},"clean_rows":CNT_T["无差异"],
 "txn_diff_total":N_SETTLE_TXN,"settle_diff_total":N_SETTLE_FIL,"diff_records":N_DIFF,
 "settle_diffs":[{"layer":s["layer"],"type":("批次未获取" if s["ref"]=="批次未获取" else ("控制数不符" if s["ref"]=="净额控制数不符" else "到账差异")),
    "batch":s["bid"],"channel":CHAN_NAME[s["chan"]],"gap":float(s["gap"])} for s in SETTLE_DIFFS],
 "bill_net":float(BILL_NET),"int_net":float(INT_NET),"net_gap":float(NET_GAP),
 "contrib_by_type":{k:str(v) for k,v in CONTRIB_BY_TYPE.items()},
 "cross_records":sum(1 for m in MATCH if m["cross"]),
 "cross_net":float(CROSS_NET),
 "dup_groups":len(DUP_GROUPS),"ctrl_bad_batch":CTRL_BAD_ID,"missing_batch":BATCHES[MISSING_BATCH]["id"],
 "per_channel":per_chan,
 "attachments":["附件01_支付对账任务书与口径规则.xlsx","附件02_渠道账单批次台账.xlsx",
   "附件03_渠道账单流水明细.xlsx","附件04_内部订单与退款流水.xlsx","附件05_资金到账流水与差错规则.xlsx"],
 "deliverable":"月末支付对账底稿.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
print("DONE")
