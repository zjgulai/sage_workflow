#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037455093206827 核验经营收入数据（棉朵BloomBaby 2026-10 国内电商常规月结收入核验）。
5渠道(天猫/京东/抖音/私域/小红书)×24SKU 双口径对账：订单流水口径 vs 财务入账口径，
定位漏入账/重复退款/补贴错配/跨期收入，输出更正清单与月度收入核验报告。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, calendar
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

TID = "7709037455093206827"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-10"
P_START, P_END = date(2026, 10, 1), date(2026, 10, 31)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def f2(x): return float(money(x))
def last_day(y, m): return calendar.monthrange(y, m)[1]
def month_add(y, m, k):
    m2 = m + k
    y2 = y + (m2 - 1) // 12
    m2 = (m2 - 1) % 12 + 1
    return y2, m2

# ---------- 主数据 ----------
# 渠道：编码, 名称, 佣金率, 结算方式
CHANNELS = [
    ("TM", "天猫", 0.050, "月结T+15"),
    ("JD", "京东", 0.045, "月结T+15"),
    ("DY", "抖音", 0.060, "月结T+7"),
    ("SZ", "私域", 0.020, "月结T+7"),
    ("XHS", "小红书", 0.055, "月结T+15"),
]
CH_NAME = {c[0]: c[1] for c in CHANNELS}
CH_RATE = {c[0]: c[2] for c in CHANNELS}
# SKU：编码, 名称, 品类, 标准单价 —— 5品类24个核心母婴SKU
SKUS = [
    ("NF101", "棉朵BloomBaby 婴幼儿配方奶粉3段 800g", "配方奶粉", 358.00),
    ("NF102", "棉朵BloomBaby 婴幼儿配方奶粉4段 800g", "配方奶粉", 368.00),
    ("NF103", "棉朵BloomBaby 有机婴幼儿配方奶粉 800g", "配方奶粉", 428.00),
    ("NF104", "棉朵BloomBaby 水解配方奶粉 800g", "配方奶粉", 499.00),
    ("NF105", "棉朵BloomBaby 婴幼儿配方奶粉1段 900g", "配方奶粉", 339.00),
    ("DC201", "棉朵BloomBaby 婴儿纸尿裤NB码 88片", "纸尿裤", 159.00),
    ("DC202", "棉朵BloomBaby 婴儿纸尿裤S码 88片", "纸尿裤", 169.00),
    ("DC203", "棉朵BloomBaby 婴儿纸尿裤M码 76片", "纸尿裤", 179.00),
    ("DC204", "棉朵BloomBaby 婴儿纸尿裤L码 68片", "纸尿裤", 189.00),
    ("DC205", "棉朵BloomBaby 婴儿纸尿裤XL码 58片", "纸尿裤", 199.00),
    ("WW301", "棉朵BloomBaby 婴儿柔湿巾 80抽×6包", "婴儿湿巾", 59.90),
    ("WW302", "棉朵BloomBaby 婴儿柔湿巾 大包装120抽×4", "婴儿湿巾", 79.90),
    ("WW303", "棉朵BloomBaby 天然棉柔巾 60抽", "婴儿湿巾", 45.00),
    ("WW304", "棉朵BloomBaby 加厚婴儿湿巾 100抽", "婴儿湿巾", 69.90),
    ("WP401", "棉朵BloomBaby 婴儿洗发沐浴二合一 300ml", "婴儿洗护", 89.00),
    ("WP402", "棉朵BloomBaby 婴儿润肤乳 200ml", "婴儿洗护", 79.00),
    ("WP403", "棉朵BloomBaby 婴儿护臀膏 40g", "婴儿洗护", 49.00),
    ("WP404", "棉朵BloomBaby 婴幼儿洗衣液 1.5L", "婴儿洗护", 69.00),
    ("WP405", "棉朵BloomBaby 婴儿润肤霜 100g", "婴儿洗护", 59.00),
    ("BF501", "棉朵BloomBaby 防胀气奶瓶 240ml", "喂养器具", 129.00),
    ("BF502", "棉朵BloomBaby 婴儿吸管杯 200ml", "喂养器具", 99.00),
    ("BF503", "棉朵BloomBaby 婴儿辅食剪", "喂养器具", 45.00),
    ("BF504", "棉朵BloomBaby 恒温调奶器", "喂养器具", 259.00),
    ("BF505", "棉朵BloomBaby 硅胶喂养勺套装", "喂养器具", 59.00),
]
SKU_NAME = {s[0]: s[1] for s in SKUS}
SKU_CAT = {s[0]: s[2] for s in SKUS}
SKU_PRICE = {s[0]: s[3] for s in SKUS}
REFUND_REASONS = ["七天无理由退货", "商品质量问题", "拍错重拍", "物流破损", "不想要了"]

# ---------- 订单流水生成（确定性） ----------
ORDERS = []
_cells = [(c[0], s[0]) for c in CHANNELS for s in SKUS]
assert len(_cells) == 120
CELLS = list(_cells)  # (ch_code, sku_code) 120格，行序固定

def xun_of(day):
    return "上旬" if day <= 10 else ("中旬" if day <= 20 else "下旬")

def make_order(ch_code, sku_code, pay_date, tag):
    ci = CELLS.index((ch_code, sku_code))
    j = tag
    qty = 1 + (ci + j) % 3
    var = ((ci * 3 + j * 5) % 5 - 2) * 0.01
    pay = money(SKU_PRICE[sku_code] * qty * (1 + var))
    subsidy = money(pay * D(str(((ci + j) % 4 + 2) * 0.01))) if (ci * 3 + j * 5) % 5 < 2 else D("0.00")
    comm = money(pay * D(str(CH_RATE[ch_code])))
    refund = money(pay * (D("0.30") + ((ci + j) % 6) * D("0.10"))) if (ci * 2 + j * 7) % 4 == 0 else D("0.00")
    net = money(pay + subsidy - comm - refund)
    y, m = pay_date.year, pay_date.month
    return dict(id="", ch=ch_code, ch_name=CH_NAME[ch_code], sku=sku_code,
                pay_date=pay_date, period=f"{y}-{m:02d}", pay=pay, refund=refund,
                subsidy=subsidy, comm=comm, net=net,
                batch=f"{ch_code}-{y}-{m:02d}-{xun_of(pay_date.day)}")

oseq = 0
for ci, (ch_code, sku_code) in enumerate(CELLS):
    n = 2 + (ci % 3)  # 每格2-4笔
    for j in range(n):
        oseq += 1
        off = (ci * 7 + j * 11) % 31
        pd = P_START + timedelta(days=off)
        o = make_order(ch_code, sku_code, pd, j)
        o["id"] = f"{ch_code}{pd:%Y%m}{oseq:05d}"
        ORDERS.append(o)
    # 边界单：ci%8==0 加9月尾单，ci%8==3 加11月头单（跨期核验样本）
    if ci % 8 == 0:
        oseq += 1
        pd = date(2026, 9, 28 + (ci // 8) % 3)
        o = make_order(ch_code, sku_code, pd, 90 + (ci // 8) % 3)
        o["id"] = f"{ch_code}{pd:%Y%m}{oseq:05d}"
        ORDERS.append(o)
    if ci % 8 == 3:
        oseq += 1
        pd = date(2026, 11, 1 + (ci // 8) % 3)
        o = make_order(ch_code, sku_code, pd, 95 + (ci // 8) % 3)
        o["id"] = f"{ch_code}{pd:%Y%m}{oseq:05d}"
        ORDERS.append(o)

assert len(ORDERS) > 340
N_ORD = len(ORDERS)
OCT_ORDERS = [o for o in ORDERS if o["period"] == "2026-10"]
SEP_ORDERS = [o for o in ORDERS if o["period"] == "2026-09"]
NOV_ORDERS = [o for o in ORDERS if o["period"] == "2026-11"]

# ---------- 异常布点（四类差异，各占互不重叠的渠道×SKU格） ----------
used_cells = set()
def cell_free(o):
    return (o["ch"], o["sku"]) not in used_cells
def mark(o):
    used_cells.add((o["ch"], o["sku"]))
    return o
def pick_spread(cands, n):
    """按渠道轮转挑选n个互不重叠格的订单，保证异常分布跨渠道。"""
    by_ch = defaultdict(list)
    for o in cands:
        by_ch[o["ch"]].append(o)
    picked = []
    chs = [c[0] for c in CHANNELS]
    i = 0
    while len(picked) < n:
        progressed = False
        for ch in chs:
            if len(picked) >= n:
                break
            while by_ch[ch] and not cell_free(by_ch[ch][0]):
                by_ch[ch].pop(0)
            if by_ch[ch]:
                picked.append(mark(by_ch[ch].pop(0)))
                progressed = True
        if not progressed:
            break
    return picked

# 1) 漏入账：6笔10月订单无任何入账记录（取支付日5-25日、退款与补贴正常的单）
miss_orders = pick_spread([o for o in ORDERS if o["period"] == "2026-10"
                           and 5 <= o["pay_date"].day <= 25], 6)
assert len(miss_orders) == 6
miss_ids = {o["id"] for o in miss_orders}

# 2) 跨期-后移：3笔10月末订单入账日期落在11月
late_orders = pick_spread([o for o in ORDERS if o["period"] == "2026-10"
                           and o["pay_date"].day >= 26], 3)
assert len(late_orders) == 3
late_ids = {o["id"] for o in late_orders}

# 3) 跨期-前移：2笔9月订单计入10月入账
early_orders = pick_spread(SEP_ORDERS, 2)
assert len(early_orders) == 2
early_ids = {o["id"] for o in early_orders}

# 4) 重复退款：4笔10月退款订单在退款台账重复登记，入账按台账双重冲减
dup_orders = pick_spread([o for o in ORDERS if o["period"] == "2026-10" and o["refund"] > 0], 4)
assert len(dup_orders) == 4
dup_ids = {o["id"] for o in dup_orders}

# 5) 补贴错配：2组配对重分类（1组同渠道跨SKU、1组跨渠道），各4格
#    源格订单补贴s被误记入目标格：源格入账- s，目标格入账+ s
def mid_pick(cands):
    free = [o for o in cands if cell_free(o)]
    return free[len(free) // 2] if free else None
# 同渠道配对：天猫源格 -> 天猫目标格（不同SKU）
src1 = mid_pick([o for o in OCT_ORDERS if o["ch"] == "TM" and o["subsidy"] > 0])
tgt1 = mid_pick([o for o in OCT_ORDERS if o["ch"] == "TM"
                 and (o["ch"], o["sku"]) != (src1["ch"], src1["sku"])])
mark(src1); mark(tgt1)
# 跨渠道配对：京东源格 -> 抖音目标格
src2 = mid_pick([o for o in OCT_ORDERS if o["ch"] == "JD" and o["subsidy"] > 0])
tgt2 = mid_pick([o for o in OCT_ORDERS if o["ch"] == "DY"])
mark(src2); mark(tgt2)
sub_pairs = []
for s_, t_ in ((src1, tgt1), (src2, tgt2)):
    sub_pairs.append(dict(src_ch=s_["ch"], src_sku=s_["sku"], src_sub=s_["subsidy"],
                          tgt_ch=t_["ch"], tgt_sku=t_["sku"], amt=s_["subsidy"]))
ADJ_ROWS = []
for p in sub_pairs:
    ADJ_ROWS.append(dict(ch=p["src_ch"], sku=p["src_sku"], amount=money(-p["amt"])))
    ADJ_ROWS.append(dict(ch=p["tgt_ch"], sku=p["tgt_sku"], amount=money(p["amt"])))
assert len(used_cells) == 6 + 3 + 2 + 4 + 4 == 19

# ---------- 退款单 ----------
REFUNDS = []
rseq = 0
for o in ORDERS:
    if o["refund"] <= 0:
        continue
    rseq += 1
    rd = o["pay_date"] + timedelta(days=1 + (rseq % 7))
    if rd.year != o["pay_date"].year or rd.month != o["pay_date"].month:
        rd = date(o["pay_date"].year, o["pay_date"].month, last_day(o["pay_date"].year, o["pay_date"].month))
    reason = REFUND_REASONS[rseq % len(REFUND_REASONS)]
    REFUNDS.append(dict(id=f"TF{rseq:05d}", order=o["id"], ch=o["ch"], ch_name=o["ch_name"],
                        sku=o["sku"], date=rd, amount=o["refund"], reason=reason, status="已完成"))
    if o["id"] in dup_ids:
        rseq += 1
        rd2 = rd + timedelta(days=1)
        if rd2.year != rd.year or rd2.month != rd.month:
            rd2 = rd
        REFUNDS.append(dict(id=f"TF{rseq:05d}", order=o["id"], ch=o["ch"], ch_name=o["ch_name"],
                            sku=o["sku"], date=rd2, amount=o["refund"], reason=reason, status="已完成"))
N_REF = len(REFUNDS)

# ---------- 财务入账明细 ----------
ENTRIES = []
eseq = 0
order_entry_period = {}
for idx, o in enumerate(ORDERS):
    if o["id"] in miss_ids:
        order_entry_period[o["id"]] = "无"
        continue
    if o["id"] in late_ids:
        ed = date(2026, 11, 3 + late_orders.index(next(x for x in late_orders if x["id"] == o["id"])) % 3)
        ep = "2026-11"
    elif o["id"] in early_ids:
        ed = date(2026, 10, 3 + early_orders.index(next(x for x in early_orders if x["id"] == o["id"])) % 3)
        ep = "2026-10"
    else:
        y, m = o["pay_date"].year, o["pay_date"].month
        off = 2 + (idx % 4)
        ed = o["pay_date"] + timedelta(days=off)
        if ed.year != y or ed.month != m:
            ed = date(y, m, last_day(y, m))
        ep = f"{y}-{m:02d}"
    amt = o["net"]
    if o["id"] in dup_ids:
        amt = money(amt - o["refund"])  # 按退款台账重复登记双重冲减
    eseq += 1
    ENTRIES.append(dict(id=f"ZR{eseq:06d}", order=o["id"], ch=o["ch"], ch_name=o["ch_name"],
                        sku=o["sku"], date=ed, period=ep, amount=amt, memo="订单收入确认"))
    order_entry_period[o["id"]] = ep
for k, a in enumerate(ADJ_ROWS):
    eseq += 1
    ENTRIES.append(dict(id=f"TZ{eseq:06d}", order="—", ch=a["ch"], ch_name=CH_NAME[a["ch"]],
                        sku=a["sku"], date=date(2026, 10, 28), period="2026-10",
                        amount=a["amount"], memo="平台补贴重分类调整"))
N_ENT = len(ENTRIES)

# ---------- 平台结算单（按渠道×支付月×旬，金额由订单流水实算） ----------
SETTLES = []
groups = defaultdict(list)
for o in ORDERS:
    groups[(o["ch"], o["pay_date"].strftime("%Y-%m"), xun_of(o["pay_date"].day))].append(o)
sseq = 0
for key in sorted(groups):
    ch_code, ym, xun = key
    rows = groups[key]
    y, m = int(ym[:4]), int(ym[5:7])
    end_day = {"上旬": 10, "中旬": 20, "下旬": last_day(y, m)}[xun]
    sdate = date(y, m, end_day) + timedelta(days=3)
    gmv = sum((o["pay"] for o in rows), D("0.00"))
    rft = sum((o["refund"] for o in rows), D("0.00"))
    sbt = sum((o["subsidy"] for o in rows), D("0.00"))
    cmt = sum((o["comm"] for o in rows), D("0.00"))
    net = sum((o["net"] for o in rows), D("0.00"))
    sseq += 1
    SETTLES.append(dict(id=f"JS{sseq:04d}", ch=ch_code, ch_name=CH_NAME[ch_code],
                        batch=f"{ch_code}-{ym}-{xun}", period=ym,
                        orders=len(rows), gmv=money(gmv), refund=money(rft),
                        subsidy=money(sbt), comm=money(cmt), net=money(net), date=sdate))
N_STL = len(SETTLES)

# ---------- 发票（按渠道×SKU月度，金额=该格10月入账合计） ----------
def cell_B(ch_code, sku_code):
    return sum((e["amount"] for e in ENTRIES if e["ch"] == ch_code and e["sku"] == sku_code
                and e["period"] == "2026-10"), D("0.00"))
INVOICES = []
iseq = 0
for ci, (ch_code, sku_code) in enumerate(CELLS):
    iseq += 1
    INVOICES.append(dict(id=f"FP{iseq:05d}", ch=ch_code, ch_name=CH_NAME[ch_code], sku=sku_code,
                         date=date(2026, 10, 25 + (ci % 5)), amount=cell_B(ch_code, sku_code),
                         typ="增值税普通发票（平台代开）", status="已开具"))
N_INV = len(INVOICES)

# ---------- 渠道×SKU 双口径对账（120格） ----------
def cell_orders(ch_code, sku_code):
    return [o for o in ORDERS if o["ch"] == ch_code and o["sku"] == sku_code]

def cell_entries(ch_code, sku_code, period="2026-10"):
    return [e for e in ENTRIES if e["ch"] == ch_code and e["sku"] == sku_code and e["period"] == period]

RECON = []
for ch_code, sku_code in CELLS:
    ords = cell_orders(ch_code, sku_code)
    ents = cell_entries(ch_code, sku_code)
    A = sum((o["net"] for o in ords if o["period"] == "2026-10"), D("0.00"))
    B = sum((e["amount"] for e in ents), D("0.00"))
    I = sum((o["net"] for o in ords if o["period"] == "2026-10" and o["id"] in miss_ids), D("0.00"))
    J = sum((o["net"] for o in ords if o["period"] == "2026-10"
             and o["id"] not in miss_ids and order_entry_period.get(o["id"]) == "2026-11"), D("0.00"))
    K = sum((o["net"] for o in ords if o["period"] == "2026-09"
             and order_entry_period.get(o["id"]) == "2026-10"), D("0.00"))
    L = sum((o["refund"] for o in ords if o["period"] == "2026-10" and o["id"] in dup_ids), D("0.00"))
    M = sum((e["amount"] for e in ENTRIES if e["ch"] == ch_code and e["sku"] == sku_code
             and e["period"] == "2026-10" and e["memo"] == "平台补贴重分类调整"), D("0.00"))
    diff = money(A - B)
    recon = money(I + J - K + L - M)
    assert abs(diff - recon) < D("0.02"), (ch_code, sku_code, diff, recon)
    comps = [x for x in (I, J, K, L, abs(M)) if x > D("0.004")]
    assert len(comps) <= 1 or (len(comps) == 1), (ch_code, sku_code, I, J, K, L, M)
    if abs(diff) < D("0.005"):
        assert len(comps) == 0, (ch_code, sku_code, diff, I, J, K, L, M)
        ctype = "无差异"
    elif I > D("0.004"):
        ctype = "漏入账"
    elif J > D("0.004") or K > D("0.004"):
        ctype = "跨期收入"
    elif L > D("0.004"):
        ctype = "重复退款"
    elif abs(M) > D("0.004"):
        ctype = "补贴错配"
    else:
        ctype = "待核查"
    RECON.append(dict(ch=ch_code, ch_name=CH_NAME[ch_code], sku=sku_code, sku_name=SKU_NAME[sku_code],
                      orders_oct=sum(1 for o in ords if o["period"] == "2026-10"),
                      A=money(A), B=money(B), diff=diff, rate=float(diff / A) if A else 0.0,
                      I=money(I), J=money(J), K=money(K), L=money(L), M=money(M), ctype=ctype))

# ---------- 汇总断言 ----------
CNT_TYPE = Counter(r["ctype"] for r in RECON)
assert CNT_TYPE["待核查"] == 0
DIFF_CELLS = [r for r in RECON if r["ctype"] != "无差异"]
assert len(DIFF_CELLS) == 19, len(DIFF_CELLS)
assert sum(CNT_TYPE[t] for t in ("漏入账", "跨期收入", "重复退款", "补贴错配")) == 19
GRAND_A = sum((r["A"] for r in RECON), D("0.00"))
GRAND_B = sum((r["B"] for r in RECON), D("0.00"))
GRAND_DIFF = money(GRAND_A - GRAND_B)
# 发票合计=入账口径B
assert sum((i["amount"] for i in INVOICES), D("0.00")) == GRAND_B
# 结算单应结算合计=订单净额合计（全期）
assert sum((s["net"] for s in SETTLES), D("0.00")) == sum((o["net"] for o in ORDERS), D("0.00"))
# B>0 全格（发票金额为正）
assert all(cell_B(c, s) > 0 for c, s in CELLS)
# 漏入账订单确实无入账
assert all(order_entry_period[o["id"]] == "无" for o in miss_orders)
# 期后/前移入账期间正确
assert all(order_entry_period[o["id"]] == "2026-11" for o in late_orders)
assert all(order_entry_period[o["id"]] == "2026-10" for o in early_orders)
# 重复退款订单入账=净额-退款额
for o in dup_orders:
    e = next(x for x in ENTRIES if x["order"] == o["id"])
    assert e["amount"] == money(o["net"] - o["refund"])
# 金额勾稽：四类影响合计=差异净额
assert money(sum((r["I"] for r in RECON), D("0")) + sum((r["J"] for r in RECON), D("0"))
             - sum((r["K"] for r in RECON), D("0")) + sum((r["L"] for r in RECON), D("0"))
             - sum((r["M"] for r in RECON), D("0"))) == GRAND_DIFF

print("orders=", N_ORD, "oct=", len(OCT_ORDERS), "sep=", len(SEP_ORDERS), "nov=", len(NOV_ORDERS))
print("refunds=", N_REF, "entries=", N_ENT, "settles=", N_STL, "invoices=", N_INV)
print("diff_cells=", len(DIFF_CELLS), "types=", dict(CNT_TYPE))
print("grand_A=", GRAND_A, "grand_B=", GRAND_B, "grand_diff=", GRAND_DIFF)
print("miss_amt=", sum((o["net"] for o in miss_orders), D("0")),
      "late_amt=", sum((o["net"] for o in late_orders), D("0")),
      "early_amt=", sum((o["net"] for o in early_orders), D("0")),
      "dup_amt=", sum((o["refund"] for o in dup_orders), D("0")),
      "sub_amt=", sum((p["amt"] for p in sub_pairs), D("0")))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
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
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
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
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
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
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no, 'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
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
# 附件01：收入核验任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "核验任务书", f"{ENTITY} · 2026-10 月度收入核验任务书", ["项目", "内容"], [
 ["核验主体", f"{COMPANY}（品牌：{ENTITY}）电商渠道收入"],
 ["核验期间", "2026-10-01 至 2026-10-31 国内电商常规月结"],
 ["核验范围", "天猫/京东/抖音/私域/小红书 5 个渠道 × 24 个核心母婴 SKU 全量订单"],
 ["数据源", "订单流水、退款单、平台结算单、发票开具、财务入账五套台账"],
 ["核验方法", "双口径对账：订单流水口径应确认收入 vs 财务入账口径收入，逐渠道×SKU勾稽"],
 ["差异类型", "漏入账、重复退款、补贴错配、跨期收入四类，逐格定位并分类"],
 ["输出要求", "月度收入核验报告.xlsx：双口径对账表、差异定位明细、更正清单、勾稽复核与统计闭合"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [26, 110])
sheet_table(wb, "双口径与勾稽口径", f"{ENTITY} · 双口径定义与勾稽规则", ["口径项", "规则", "说明"], [
 ["订单流水口径应确认收入", "支付金额 + 平台补贴 − 平台佣金 − 退款金额", "按订单支付日期归属当月；退款随订单归属期冲减（简化口径）"],
 ["财务入账口径收入", "财务入账明细中入账日期归属2026-10的入账金额合计", "含订单收入确认分录与期末调整分录"],
 ["对账粒度", "渠道×SKU = 5×24 = 120 格", "逐格计算两口径差异与差异率"],
 ["差异额", "差异额 = 订单口径应确认收入 − 入账口径收入", "正值=入账偏少（漏记/多冲），负值=入账偏多（跨期前移/重分类）"],
 ["差异率", "差异率 = 差异额 ÷ 订单口径应确认收入", "保留6位小数；分母为0按0处理"],
 ["金额精度", "Decimal + ROUND_HALF_UP 保留2位", "百分比保留6位小数"],
 ["勾稽要求", "分项合计=合计；五套台账交叉勾稽差异=0", "订单/退款/结算/发票/入账全部闭合"],
 ["期后事项", "入账明细含2026-09与2026-11记录", "用于判定跨期收入方向，不计入当期两口径"]], [22, 56, 66])
sheet_table(wb, "差异类型与更正", f"{ENTITY} · 差异类型判定与更正规则", ["差异类型", "判定线索", "更正原则"], [
 ["漏入账", "订单已完成平台结算但入账台账无对应记录（无论当期或期后）", "按订单净额补记收入，核对结算回款"],
 ["重复退款", "同一订单同一退款金额在退款台账登记两笔以上，入账按台账双重冲减", "补回多冲减的收入，核查退款是否真实重复支付"],
 ["补贴错配", "平台补贴归属渠道/SKU与订单流水不一致（配对重分类，渠道合计不变）", "更正补贴归属对象，不调整收入总额"],
 ["跨期收入", "10月订单于11月入账（后移）或9月订单计入10月入账（前移）", "后移：10月补记、11月冲回；前移：10月冲减、转回9月"],
 ["判定优先级", "先按单格唯一成因归类；一格仅归一类", "成因金额与差异额勾稽一致才成立"],
 ["更正清单", "逐格列示差异类型、差异额、更正金额与分录建议", "更正后入账口径=订单口径，差异清零"]],
 [16, 66, 56])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合口径", ["项目", "口径", "闭合要求"], [
 ["对账覆盖", "5渠道×24SKU=120格全覆盖", "逐格判定=120行"],
 ["订单闭合", "订单笔数按渠道×SKU×支付期间汇总", "与订单流水台账一致"],
 ["退款勾稽", "退款台账金额合计 vs 订单退款金额合计", "差异=重复登记部分，须定位"],
 ["结算勾稽", "平台结算单应结算金额 vs 同批次订单净额", "逐批次差异=0"],
 ["发票勾稽", "发票开具金额合计 vs 入账口径收入", "逐渠道×SKU差异=0"],
 ["差异闭合", "各差异类型影响金额合计=差异净额", "分类合计与总差异勾稽差=0"],
 ["更正闭合", "更正后入账口径=订单口径应确认收入", "更正清单合计=差异净额"]],
 [16, 52, 52])
wb.save(os.path.join(ATT, "附件01_收入核验任务书与口径规则.xlsx"))

# 附件02：渠道与SKU主数据
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "渠道主数据", f"{ENTITY} · 电商渠道主数据与结算规则",
 ["渠道编码", "渠道名称", "平台佣金率", "结算方式", "补贴政策说明"],
 [[c[0], c[1], c[2], c[3], "平台承担部分优惠由平台补贴，随订单确认收入"] for c in CHANNELS],
 [12, 12, 12, 12, 56], {3: PCT6})
sheet_table(wb, "SKU主数据", f"{ENTITY} · 24个核心母婴SKU主数据",
 ["SKU编码", "SKU名称", "品类", "标准单价(元)"],
 [[s[0], s[1], s[2], f2(s[3])] for s in SKUS],
 [12, 56, 12, 14], {4: NUM2})
sheet_table(wb, "口径说明", f"{ENTITY} · 主数据口径", ["字段", "说明"], [
 ["渠道佣金率", "按订单支付金额计提的平台佣金，随订单从收入中扣减"],
 ["平台补贴", "平台承担的优惠券/满减补贴部分，计入商家收入"],
 ["标准单价", "SKU目录标价，用于订单金额复核；订单实付含数量与优惠变动"],
 ["品类", "配方奶粉/纸尿裤/婴儿湿巾/婴儿洗护/喂养器具五大类"],
 ["结算方式", "各平台月结周期，决定平台结算单出具节奏，不改变收入归属期"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件02_渠道与SKU主数据.xlsx"))

# 附件03：订单流水与退款台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
ord_rows = [[o["id"], o["ch_name"], o["sku"], o["pay_date"], f2(o["pay"]), f2(o["refund"]),
             f2(o["subsidy"]), f2(o["comm"]), o["batch"]] for o in ORDERS]
sheet_table(wb, "订单流水", f"{ENTITY} · 订单流水台账（含9月尾单与11月头单）",
 ["订单号", "渠道", "SKU编码", "支付日期", "支付金额", "退款金额", "平台补贴", "平台佣金", "结算批次"],
 ord_rows, [18, 10, 12, 14, 14, 12, 12, 12, 20],
 {4: "yyyy-mm-dd", 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2},
 ["支付金额为买家实付；退款金额为该订单累计退款；平台补贴为平台承担优惠；佣金按渠道费率计提；结算批次=渠道×支付月×旬。"])
ref_rows = [[r["id"], r["order"], r["ch_name"], r["sku"], r["date"], f2(r["amount"]),
             r["reason"], r["status"]] for r in REFUNDS]
sheet_table(wb, "退款单", f"{ENTITY} · 退款单台账",
 ["退款单号", "订单号", "渠道", "SKU编码", "退款日期", "退款金额", "退款原因", "状态"],
 ref_rows, [14, 18, 10, 12, 14, 12, 18, 10],
 {5: "yyyy-mm-dd", 6: NUM2})
sheet_table(wb, "口径说明", f"{ENTITY} · 订单与退款口径", ["字段", "说明"], [
 ["支付日期", "买家完成支付日期；收入归属期按支付当月确定"],
 ["归属期", "订单收入归属月份=支付日期所在月（9月/10月/11月）"],
 ["退款金额", "订单维度累计退款额；退款单按退款事件逐笔登记"],
 ["平台补贴", "平台承担的优惠补贴，计入商家收入，与支付金额一并确认"],
 ["平台佣金", "按渠道佣金率×支付金额计提，从收入中扣减"],
 ["结算批次", "渠道×支付月×旬的结算单位，与平台结算单勾稽"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件03_订单流水与退款台账.xlsx"))

# 附件04：平台结算单与发票台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
stl_rows = [[s["id"], s["ch_name"], s["batch"], s["period"], s["orders"], f2(s["gmv"]),
             f2(s["refund"]), f2(s["subsidy"]), f2(s["comm"]), f2(s["net"]), s["date"]] for s in SETTLES]
sheet_table(wb, "平台结算单", f"{ENTITY} · 平台结算单台账（渠道×支付月×旬）",
 ["结算单号", "渠道", "结算批次", "期间", "订单笔数", "支付金额合计", "退款合计", "补贴合计", "佣金合计", "应结算金额", "结算日期"],
 stl_rows, [12, 10, 20, 10, 10, 14, 12, 12, 12, 14, 14],
 {4: "yyyy-mm-dd", 5: INT, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2, 11: "yyyy-mm-dd"},
 ["应结算金额=支付合计+补贴合计−退款合计−佣金合计；与同批次订单净额勾稽。"])
inv_rows = [[i["id"], i["ch_name"], i["sku"], i["date"], f2(i["amount"]), i["typ"], i["status"]] for i in INVOICES]
sheet_table(wb, "发票开具", f"{ENTITY} · 发票开具台账（渠道×SKU月度）",
 ["发票号", "渠道", "SKU编码", "开票日期", "开票金额", "发票类型", "状态"],
 inv_rows, [14, 10, 12, 14, 14, 30, 10],
 {4: "yyyy-mm-dd", 5: NUM2})
sheet_table(wb, "口径说明", f"{ENTITY} · 结算与发票口径", ["字段", "说明"], [
 ["结算批次", "渠道×支付月×旬；上旬=1-10日、中旬=11-20日、下旬=21日以后"],
 ["应结算金额", "平台应付商家的结算净额，与订单净额勾稽"],
 ["结算日期", "平台出具结算单日期；下旬批次可能落在次月初，不改变收入归属期"],
 ["发票开具", "按渠道×SKU月度汇总开具增值税普通发票（平台代开）"],
 ["开票金额", "与该格财务入账口径收入一致，核对票实相符"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件04_平台结算单与发票台账.xlsx"))

# 附件05：财务入账台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
ent_rows = [[e["id"], e["order"], e["ch_name"], e["sku"], e["date"], f2(e["amount"]), e["memo"]] for e in ENTRIES]
sheet_table(wb, "入账明细", f"{ENTITY} · 财务入账明细台账（2026-09至2026-11）",
 ["入账单号", "订单号", "渠道", "SKU编码", "入账日期", "入账金额", "摘要"],
 ent_rows, [14, 18, 10, 12, 14, 14, 22],
 {5: "yyyy-mm-dd", 6: NUM2},
 ["入账金额含订单净额（支付+补贴−佣金−退款）及期末调整分录；入账期间按入账日期归属月。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 入账口径", ["字段", "说明"], [
 ["入账日期", "财务确认入账日期；归属期=入账日期所在月"],
 ["入账金额", "正数为收入确认，负数为调整/冲减分录"],
 ["摘要", "订单收入确认=按订单净额入账；平台补贴重分类调整=补贴归属调整分录"],
 ["订单号", "对应订单流水订单号；调整分录无对应订单以—列示"],
 ["核验要点", "10月订单应有10月入账；9月/11月记录用于跨期判定"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件05_财务入账台账.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
# 核验底稿布局（先算行位，公式引用的唯一事实源）
LAY = {}
r = 5
LAY["ch_title"] = r; r += 2          # r5 title, r6 header -> data r7-11
LAY["ch_s"], LAY["ch_e"] = 7, 11
r = 13
LAY["sku_title"] = r; r += 2          # r14 header -> data r15-38
LAY["sku_s"], LAY["sku_e"] = 15, 15 + len(SKUS) - 1
r = LAY["sku_e"] + 2                   # 口径说明 notes
LAY["note_s"] = r; r += 4
LAY["ord_title"] = r; r += 2          # title+header -> data
LAY["ord_s"] = r; LAY["ord_e"] = r + N_ORD - 1; r = LAY["ord_e"] + 2
LAY["ref_title"] = r; r += 2
LAY["ref_s"] = r; LAY["ref_e"] = r + N_REF - 1; r = LAY["ref_e"] + 2
LAY["stl_title"] = r; r += 2
LAY["stl_s"] = r; LAY["stl_e"] = r + N_STL - 1; r = LAY["stl_e"] + 2
LAY["inv_title"] = r; r += 2
LAY["inv_s"] = r; LAY["inv_e"] = r + N_INV - 1; r = LAY["inv_e"] + 2
LAY["ent_title"] = r; r += 2
LAY["ent_s"] = r; LAY["ent_e"] = r + N_ENT - 1
# 单元格行位映射（1-based 数据行）
ORD_ROW = {o["id"]: LAY["ord_s"] + i for i, o in enumerate(ORDERS)}
REF_ROW = {x["id"]: LAY["ref_s"] + i for i, x in enumerate(REFUNDS)}
ENT_ROW = {x["id"]: LAY["ent_s"] + i for i, x in enumerate(ENTRIES)}
STL_ROW = {x["id"]: LAY["stl_s"] + i for i, x in enumerate(SETTLES)}
# 区域引用（核验底稿内）
B = "'核验底稿'!"
ORD = {k: f"{B}${col}${LAY['ord_s']}:${col}${LAY['ord_e']}" for k, col in
       dict(id="A", ch="B", sku="C", date="D", period="E", pay="F", refund="G",
            subsidy="H", comm="I", net="J", batch="K", booked="L", nomiss="M",
            epd="N", dupf="O").items()}
REF = {k: f"{B}${col}${LAY['ref_s']}:${col}${LAY['ref_e']}" for k, col in
       dict(id="A", order="B", ch="C", sku="D", date="E", amount="F", reason="G", status="H").items()}
STL = {k: f"{B}${col}${LAY['stl_s']}:${col}${LAY['stl_e']}" for k, col in
       dict(id="A", ch="B", batch="C", period="D", orders="E", gmv="F", refund="G",
            subsidy="H", comm="I", net="J", date="K").items()}
INV = {k: f"{B}${col}${LAY['inv_s']}:${col}${LAY['inv_e']}" for k, col in
       dict(id="A", ch="B", sku="C", date="D", amount="E", typ="F", status="G").items()}
ENT = {k: f"{B}${col}${LAY['ent_s']}:${col}${LAY['ent_e']}" for k, col in
       dict(id="A", order="B", ch="C", sku="D", date="E", period="F", amount="G", memo="H").items()}
TJA = "'双口径对账'"; TJD = "'差异定位明细'"; TJC = "'更正清单'"; TJS = "'结算勾稽复核'"; TJV = "'核验结论总览'"; TJT = "'统计与核验'"
RECON_S, RECON_E = 4, 4 + len(RECON) - 1           # 4..123
DREC_S = 5                                          # 差异定位明细数据起始行
CXC_S = 4                                           # 更正清单数据起始行
STLREC_S = 4                                        # 结算勾稽复核数据起始行
OV_S = 10                                           # 总览指标起始行

# 各类差异金额合计（供总览与stats）
T_CNT = {t: CNT_TYPE[t] for t in ("漏入账", "跨期收入", "重复退款", "补贴错配")}
SUM = {t: {c: sum((r[c] for r in RECON if r["ctype"] == t), D("0.00")) for c in ("I", "J", "K", "L", "M")}
       for t in T_CNT}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验结论总览"
ws.cell(1, 1, f"{ENTITY} · 2026-10 月度收入核验报告").font = TF; ws.merge_cells("A1:C1")
for row, label, val in [
    (3, "核验期间", "2026-10-01 至 2026-10-31（国内电商常规月结）"),
    (4, "核验范围", "天猫/京东/抖音/私域/小红书 5渠道 × 24个核心母婴SKU = 120格"),
    (5, "订单口径", "应确认收入 = 支付金额 + 平台补贴 − 平台佣金 − 退款金额（按支付当月归属）"),
    (6, "入账口径", "财务入账金额（入账日期归属2026-10的分录合计）"),
    (7, "差异类型", "漏入账 / 重复退款 / 补贴错配 / 跨期收入 四类互斥归类"),
    (8, "更正截止", "2026-11-06 前完成更正分录与台账补正")]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val); ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
for j, h in enumerate(["指标", "结果", "依据"], 1):
    put(ws, 9, j, h, bold=True, fill=HDR)
N_RANGE = f"{TJA}!$N${RECON_S}:$N${RECON_E}"
overview = [
    ("渠道数", (f"=COUNTA({B}$B${LAY['ch_s']}:$B${LAY['ch_e']})", 5), "INT", "渠道主数据"),
    ("SKU数", (f"=COUNTA({B}$A${LAY['sku_s']}:$A${LAY['sku_e']})", 24), "INT", "SKU主数据"),
    ("对账单元格数", (f"=COUNTA({TJA}!$A${RECON_S}:$A${RECON_E})", 120), "INT", "5×24全覆盖"),
    ("订单总数", (f"=COUNTA({ORD['id']})", N_ORD), "INT", "订单流水快照"),
    ("10月订单数", (f"=COUNTIFS({ORD['period']},\"2026-10\")", len(OCT_ORDERS)), "INT", "归属期=2026-10"),
    ("退款单数", (f"=COUNTA({REF['id']})", N_REF), "INT", "退款单快照"),
    ("入账分录数", (f"=COUNTA({ENT['id']})", N_ENT), "INT", "入账明细快照"),
    ("结算单数", (f"=COUNTA({STL['id']})", N_STL), "INT", "平台结算单快照"),
    ("发票数", (f"=COUNTA({INV['id']})", N_INV), "INT", "发票开具快照"),
    ("差异单元格数", (f"=120-COUNTIF({N_RANGE},\"无差异\")", len(DIFF_CELLS)), "INT", "差异类型≠无差异"),
    ("漏入账单元格数", (f'=COUNTIF({N_RANGE},"漏入账")', T_CNT["漏入账"]), "INT", "差异分类"),
    ("漏入账差异金额", (f'=SUMIFS({TJA}!$I${RECON_S}:$I${RECON_E},{N_RANGE},"漏入账")', f2(SUM["漏入账"]["I"])), "NUM2", "订单口径−入账口径"),
    ("跨期收入单元格数", (f'=COUNTIF({N_RANGE},"跨期收入")', T_CNT["跨期收入"]), "INT", "差异分类"),
    ("期后跨期金额(10月单10月后入账)", (f'=SUMIFS({TJA}!$J${RECON_S}:$J${RECON_E},{N_RANGE},"跨期收入")', f2(SUM["跨期收入"]["J"])), "NUM2", "10月订单11月入账"),
    ("前期前移金额(9月单计10月)", (f'=SUMIFS({TJA}!$K${RECON_S}:$K${RECON_E},{N_RANGE},"跨期收入")', f2(SUM["跨期收入"]["K"])), "NUM2", "9月订单计入10月"),
    ("重复退款单元格数", (f'=COUNTIF({N_RANGE},"重复退款")', T_CNT["重复退款"]), "INT", "差异分类"),
    ("重复退款差异金额", (f'=SUMIFS({TJA}!$L${RECON_S}:$L${RECON_E},{N_RANGE},"重复退款")', f2(SUM["重复退款"]["L"])), "NUM2", "退款台账重复登记"),
    ("补贴错配单元格数", (f'=COUNTIF({N_RANGE},"补贴错配")', T_CNT["补贴错配"]), "INT", "差异分类"),
    ("补贴错配净影响", (f'=SUMIFS({TJA}!$M${RECON_S}:$M${RECON_E},{N_RANGE},"补贴错配")', f2(SUM["补贴错配"]["M"])), "NUM2", "配对重分类净额≈0"),
    ("订单口径收入合计", (f"=SUM({TJA}!$E${RECON_S}:$E${RECON_E})", f2(GRAND_A)), "NUM2", "120格合计"),
    ("入账口径收入合计", (f"=SUM({TJA}!$F${RECON_S}:$F${RECON_E})", f2(GRAND_B)), "NUM2", "120格合计"),
    ("差异净额合计", (f"=SUM({TJA}!$G${RECON_S}:$G${RECON_E})", f2(GRAND_DIFF)), "NUM2", "订单口径−入账口径"),
    ("更正后收入合计", (f"=SUM({TJA}!$F${RECON_S}:$F${RECON_E})+SUM({TJA}!$G${RECON_S}:$G${RECON_E})", f2(GRAND_A)), "NUM2", "入账口径+差异=订单口径"),
    ("发票开具合计", (f"=SUM({INV['amount']})", f2(GRAND_B)), "NUM2", "票实相符"),
    ("结算勾稽不一致批次", (f'=COUNTIF({TJS}!$I${STLREC_S}:$I${STLREC_S + N_STL - 1},"不一致")', 0), "INT", "平台侧勾稽"),
]
for i, (name, (fml, exp), kind, note) in enumerate(overview, OV_S):
    put(ws, i, 1, name, bold=True)
    put(ws, i, 2, (fml, exp), fmt=NUM2 if kind == "NUM2" else INT)
    put(ws, i, 3, note)
autowidth(ws, [30, 22, 40]); wrap_all(ws, 1)

# 双口径对账（120格）
ws = wb.create_sheet("双口径对账")
ph = ["渠道", "SKU编码", "SKU名称", "订单笔数", "订单口径净收入", "入账口径收入", "差异额", "差异率",
      "漏入账影响", "期后跨期影响", "前期前移影响", "重复退款影响", "补贴错配影响", "差异类型"]
ws.cell(1, 1, f"{ENTITY} · 双口径收入对账（5渠道×24SKU=120格）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 32
for i, rc in enumerate(RECON):
    row = RECON_S + i
    vals = [rc["ch_name"], rc["sku"], rc["sku_name"],
        (f"=COUNTIFS({ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-10\")", rc["orders_oct"]),
        (f"=SUMIFS({ORD['net']},{ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-10\")", f2(rc["A"])),
        (f"=SUMIFS({ENT['amount']},{ENT['ch']},$A{row},{ENT['sku']},$B{row},{ENT['period']},\"2026-10\")", f2(rc["B"])),
        (f"=E{row}-F{row}", f2(rc["diff"])),
        (f"=IF(E{row}=0,0,G{row}/E{row})", rc["rate"]),
        (f"=SUMIFS({ORD['net']},{ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-10\",{ORD['nomiss']},1)", f2(rc["I"])),
        (f"=SUMIFS({ORD['net']},{ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-10\",{ORD['epd']},\"2026-11\")", f2(rc["J"])),
        (f"=SUMIFS({ORD['net']},{ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-09\",{ORD['epd']},\"2026-10\")", f2(rc["K"])),
        (f"=SUMIFS({ORD['refund']},{ORD['ch']},$A{row},{ORD['sku']},$B{row},{ORD['period']},\"2026-10\",{ORD['dupf']},1)", f2(rc["L"])),
        (f"=SUMIFS({ENT['amount']},{ENT['ch']},$A{row},{ENT['sku']},$B{row},{ENT['period']},\"2026-10\",{ENT['memo']},\"平台补贴重分类调整\")", f2(rc["M"])),
        (f'=IF(ABS(G{row})<0.005,"无差异",IF(I{row}>0.004,"漏入账",IF(OR(J{row}>0.004,K{row}>0.004),"跨期收入",IF(L{row}>0.004,"重复退款",IF(ABS(M{row})>0.004,"补贴错配","待核查")))))', rc["ctype"]),
    ]
    fmts = {4: INT, 5: NUM2, 6: NUM2, 7: NUM2, 8: PCT6, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 13: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
TR = RECON_E + 2
put(ws, TR, 1, "合计", bold=True)
for col, (rng, exp) in {5: (f"E{RECON_S}:E{RECON_E}", f2(GRAND_A)), 6: (f"F{RECON_S}:F{RECON_E}", f2(GRAND_B)),
                        7: (f"G{RECON_S}:G{RECON_E}", f2(GRAND_DIFF))}.items():
    put(ws, TR, col, (f"=SUM({rng})", exp), fmt=NUM2, bold=True)
put(ws, TR, 9, (f"=SUM(I{RECON_S}:I{RECON_E})", f2(sum(r["I"] for r in RECON))), fmt=NUM2, bold=True)
put(ws, TR, 10, (f"=SUM(J{RECON_S}:J{RECON_E})", f2(sum(r["J"] for r in RECON))), fmt=NUM2, bold=True)
put(ws, TR, 11, (f"=SUM(K{RECON_S}:K{RECON_E})", f2(sum(r["K"] for r in RECON))), fmt=NUM2, bold=True)
put(ws, TR, 12, (f"=SUM(L{RECON_S}:L{RECON_E})", f2(sum(r["L"] for r in RECON))), fmt=NUM2, bold=True)
put(ws, TR, 13, (f"=SUM(M{RECON_S}:M{RECON_E})", f2(sum(r["M"] for r in RECON))), fmt=NUM2, bold=True)
put(ws, TR + 2, 1, "勾稽说明：差异额=订单口径净收入−入账口径收入；漏入账/期后跨期/前期前移/重复退款/补贴错配五列为差异归因分解，合计=差异额；差异类型按单格唯一成因互斥归类。", )
ws.cell(TR + 2, 1).font = NF; ws.merge_cells(start_row=TR + 2, start_column=1, end_row=TR + 2, end_column=14)
autowidth(ws, [10, 12, 40, 10, 16, 16, 14, 10, 14, 14, 14, 14, 14, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 差异定位明细（逐笔异常证据）
loc_rows = []
for o in miss_orders:
    loc_rows.append(["漏入账", o["ch_name"], o["sku"], SKU_NAME[o["sku"]], o["id"], o["pay_date"],
        (f"={B}J{ORD_ROW[o['id']]}", f2(o["net"])), "入账调增",
        "订单已完成平台结算，财务入账台账无对应记录（当期与期后均无）",
        "按订单净额补记收入，核对平台结算回款与发票开具"])
for o in late_orders:
    loc_rows.append(["跨期收入", o["ch_name"], o["sku"], SKU_NAME[o["sku"]], o["id"], o["pay_date"],
        (f"={B}J{ORD_ROW[o['id']]}", f2(o["net"])), "跨期调增（10月确认）",
        "10月订单于11月入账，收入跨期挂账",
        "10月补记收入，11月对应冲回，核对期后入账分录"])
for o in early_orders:
    loc_rows.append(["跨期收入", o["ch_name"], o["sku"], SKU_NAME[o["sku"]], o["id"], o["pay_date"],
        (f"={B}J{ORD_ROW[o['id']]}", f2(o["net"])), "跨期调减（10月冲回）",
        "9月订单计入10月入账，收入跨期前移",
        "10月冲减收入并转回2026-09确认，核对入账归属期"])
for o in dup_orders:
    rids = [x["id"] for x in REFUNDS if x["order"] == o["id"]]
    dup_rid = rids[-1]
    rd = next(x["date"] for x in REFUNDS if x["id"] == dup_rid)
    loc_rows.append(["重复退款", o["ch_name"], o["sku"], SKU_NAME[o["sku"]], "、".join(rids), rd,
        (f"={B}F{REF_ROW[dup_rid]}", f2(o["refund"])), "入账调增",
        "退款台账同一订单同额退款登记两笔，财务入账按台账双重冲减",
        "补回多冲减的收入，核查是否真实重复退款并追回多退款项"])
for p in sub_pairs:
    for side, ch, sku, other, sign in (("src", p["src_ch"], p["src_sku"], p["tgt_sku"], -1),
                                      ("tgt", p["tgt_ch"], p["tgt_sku"], p["src_sku"], +1)):
        ae = next(e for e in ENTRIES if e["memo"] == "平台补贴重分类调整"
                  and e["ch"] == ch and e["sku"] == sku and e["amount"] == money(sign * p["amt"]))
        loc_rows.append(["补贴错配", CH_NAME[ch], sku, SKU_NAME[sku], ae["id"], ae["date"],
            (f"={B}G{ENT_ROW[ae['id']]}", f2(ae["amount"])),
            "补贴调出（误记方）" if sign < 0 else "补贴调入（误记方）",
            f"平台补贴{p['amt']:.2f}元归属{SKU_NAME[sku]}，误记入{SKU_NAME[other]}名下",
            "更正平台补贴归属SKU，不调整收入总额，复核结算单补贴分摊"])
assert len(loc_rows) == 6 + 3 + 2 + 4 + 4 == 19

ws = wb.create_sheet("差异定位明细")
lh = ["序号", "差异类型", "渠道", "SKU编码", "SKU名称", "关联单据", "单据日期", "涉及金额", "差异方向", "根因说明", "更正建议"]
ws.cell(1, 1, f"{ENTITY} · 差异定位明细（19笔异常证据）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lh))
for j, h in enumerate(lh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, lr in enumerate(loc_rows):
    row = DREC_S + i
    vals = [i + 1, lr[0], lr[1], lr[2], lr[3], lr[4], lr[5], lr[6], lr[7], lr[8], lr[9]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 7 else NUM2 if j == 8 else INT if j == 1 else None)
autowidth(ws, [6, 10, 10, 12, 40, 30, 12, 14, 18, 52, 46]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 更正清单（逐差异格）
ws = wb.create_sheet("更正清单")
ch_h = ["渠道", "SKU编码", "SKU名称", "差异类型", "差异额", "更正金额", "更正分录建议", "核验依据", "责任岗位", "完成时限"]
ws.cell(1, 1, f"{ENTITY} · 收入核验更正清单（19格）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_h))
for j, h in enumerate(ch_h, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
ADVICE = {
 "漏入账": "借：应收账款—平台  贷：营业收入—线上平台销售（按订单净额补记）",
 "重复退款": "借：营业收入—线上平台销售（补回多冲部分） 贷：其他应付款—平台；同步核查退款",
 "补贴错配": "不调整收入总额：将平台补贴归属由误记SKU更正至正确SKU（损益类内部重分类）",
}
BASIS = {
 "漏入账": "附件03订单流水已结算、附件05入账明细无对应记录",
 "跨期收入": "附件05入账日期归属期与订单支付期不一致",
 "重复退款": "附件03退款单同订单同金额重复登记、附件05入账双重冲减",
 "补贴错配": "附件05调整分录补贴归属与附件03订单补贴归属不一致",
}
ci = 0
for i, rc in enumerate(RECON):
    if rc["ctype"] == "无差异":
        continue
    row = CXC_S + ci; ci += 1
    drow = RECON_S + i
    if rc["ctype"] == "跨期收入":
        advice = ("10月补记收入：借：应收账款  贷：营业收入；11月对应冲回"
                  if rc["J"] > D("0.004") else
                  "10月冲减收入转回9月：借：营业收入  贷：应收账款")
    else:
        advice = ADVICE[rc["ctype"]]
    vals = [rc["ch_name"], rc["sku"], rc["sku_name"], rc["ctype"],
            (f"={TJA}!G{drow}", f2(rc["diff"])), (f"={TJA}!G{drow}", f2(rc["diff"])),
            advice, BASIS[rc["ctype"]], "财务共享中心-收入核算组", "2026-11-06"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (5, 6) else None)
assert ci == 19
autowidth(ws, [10, 12, 40, 10, 14, 14, 60, 52, 20, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 结算勾稽复核（平台侧 vs 订单侧，逐批次）
ws = wb.create_sheet("结算勾稽复核")
sh = ["结算单号", "渠道", "结算批次", "期间", "订单笔数", "订单净额合计", "应结算金额", "差异", "核验结果"]
ws.cell(1, 1, f"{ENTITY} · 平台结算单勾稽复核（逐批次）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sh))
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, s in enumerate(SETTLES):
    row = STLREC_S + i
    vals = [s["id"], s["ch_name"], s["batch"], s["period"],
        (f"=COUNTIFS({ORD['batch']},$C{row})", s["orders"]),
        (f"=SUMIFS({ORD['net']},{ORD['batch']},$C{row})", f2(s["net"])),
        (f"={B}J{STL_ROW[s['id']]}", f2(s["net"])),
        (f"=F{row}-G{row}", 0.0),
        (f'=IF(ABS(H{row})<0.005,"一致","不一致")', "一致")]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if False else (INT if j == 5 else NUM2 if j in (6, 7, 8) else None))
put(ws, STLREC_S + N_STL + 1, 1, "勾稽说明：订单净额合计=同结算批次订单（支付+补贴−佣金−退款）合计；应结算金额取自平台结算单；差异=0证明平台侧数据一致，收入差异均来自财务入账环节。", )
ws.cell(STLREC_S + N_STL + 1, 1).font = NF; ws.merge_cells(start_row=STLREC_S + N_STL + 1, start_column=1, end_row=STLREC_S + N_STL + 1, end_column=9)
autowidth(ws, [12, 10, 20, 10, 10, 16, 16, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 核验底稿（公式唯一数据源快照）
ws = wb.create_sheet("核验底稿")
ws.cell(1, 1, f"{ENTITY} · 2026-10 收入核验计算底稿快照").font = TF; ws.merge_cells("A1:O1")
ws.cell(3, 1, "本表为复算公式唯一数据源：渠道/SKU主数据、订单流水（J净额/L已入账/M未入账/O退款重复为辅助公式列）、"
              "退款单、平台结算单、发票、入账明细。订单净额=支付+补贴−佣金−退款；关联入账期间为该订单入账归属月（无=未入账）。"
              "辅助列口径：已入账金额=入账明细按订单号汇总（不限期间）；未入账标记=已入账金额为0；"
              "退款重复标记=同订单同退款金额在退款台账出现两笔以上。").font = NF
ws.merge_cells("A3:O3"); ws.row_dimensions[3].height = 44
# 一、渠道主数据
ws.cell(LAY["ch_title"], 1, "一、渠道主数据").font = HF; ws.merge_cells(start_row=LAY["ch_title"], start_column=1, end_row=LAY["ch_title"], end_column=4)
for j, h in enumerate(["渠道编码", "渠道名称", "佣金率", "结算方式"], 1): put(ws, LAY["ch_title"] + 1, j, h, bold=True, fill=HDR)
for i, c in enumerate(CHANNELS):
    row = LAY["ch_s"] + i
    for j, v in enumerate([c[0], c[1], c[2], c[3]], 1):
        put(ws, row, j, v, fmt=PCT6 if j == 3 else None)
# 二、SKU主数据
ws.cell(LAY["sku_title"], 1, "二、SKU主数据（24个核心母婴SKU）").font = HF; ws.merge_cells(start_row=LAY["sku_title"], start_column=1, end_row=LAY["sku_title"], end_column=4)
for j, h in enumerate(["SKU编码", "SKU名称", "品类", "标准单价(元)"], 1): put(ws, LAY["sku_title"] + 1, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS):
    row = LAY["sku_s"] + i
    for j, v in enumerate([s[0], s[1], s[2], f2(s[3])], 1):
        put(ws, row, j, v, fmt=NUM2 if j == 4 else None)
# 口径说明
for k, n in enumerate([
    "三、订单流水快照：支付日期为买家支付日；归属期=支付当月；结算批次=渠道×支付月×旬。",
    "订单净额=支付金额+平台补贴−平台佣金−退款金额；已入账金额按订单号汇总入账明细（含期后入账）。",
    "未入账标记=1表示该订单在入账明细中无任何记录（漏入账候选）；关联入账期间区分当期/期后/前期入账。",
    "退款重复标记=1表示同一订单同一退款金额在退款台账登记两笔以上（重复退款候选）。",
    "四、退款单/平台结算单/发票/入账明细快照与附件03/04/05台账一致，金额单位元。"], LAY["note_s"]):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=15)
# 三、订单流水快照
ws.cell(LAY["ord_title"], 1, "三、订单流水快照（含复算辅助列）").font = HF; ws.merge_cells(start_row=LAY["ord_title"], start_column=1, end_row=LAY["ord_title"], end_column=15)
ord_h = ["订单号", "渠道", "SKU编码", "支付日期", "归属期", "支付金额", "退款金额", "平台补贴", "平台佣金",
         "订单净额", "结算批次", "已入账金额", "未入账标记", "关联入账期间", "退款重复标记"]
for j, h in enumerate(ord_h, 1): put(ws, LAY["ord_title"] + 1, j, h, bold=True, fill=HDR)
ws.row_dimensions[LAY["ord_title"] + 1].height = 30
booked_map = {}
for e in ENTRIES:
    if e["order"] != "—":
        booked_map[e["order"]] = e["amount"]
for i, o in enumerate(ORDERS):
    row = LAY["ord_s"] + i
    booked = booked_map.get(o["id"], D("0.00"))
    dupf = 1 if (o["id"] in dup_ids and o["refund"] > 0) else 0
    vals = [o["id"], o["ch_name"], o["sku"], o["pay_date"], o["period"],
            f2(o["pay"]), f2(o["refund"]), f2(o["subsidy"]), f2(o["comm"]),
            (f"=F{row}+H{row}-I{row}-G{row}", f2(o["net"])),
            o["batch"],
            (f"=SUMIFS({ENT['amount']},{ENT['order']},$A{row})", f2(booked)),
            (f"=IF(L{row}=0,1,0)", 1 if booked == 0 else 0),
            order_entry_period[o["id"]],
            (f'=IF(AND(G{row}>0,COUNTIFS({REF["order"]},$A{row},{REF["amount"]},G{row})>1),1,0)', dupf)]
    fmts = {4: "yyyy-mm-dd", 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2, 12: NUM2, 13: INT, 15: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
# 四、退款单快照
ws.cell(LAY["ref_title"], 1, "四、退款单快照").font = HF; ws.merge_cells(start_row=LAY["ref_title"], start_column=1, end_row=LAY["ref_title"], end_column=8)
ref_h = ["退款单号", "订单号", "渠道", "SKU编码", "退款日期", "退款金额", "退款原因", "状态"]
for j, h in enumerate(ref_h, 1): put(ws, LAY["ref_title"] + 1, j, h, bold=True, fill=HDR)
for i, x in enumerate(REFUNDS):
    row = LAY["ref_s"] + i
    for j, v in enumerate([x["id"], x["order"], x["ch_name"], x["sku"], x["date"], f2(x["amount"]), x["reason"], x["status"]], 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 5 else NUM2 if j == 6 else None)
# 五、平台结算单快照
ws.cell(LAY["stl_title"], 1, "五、平台结算单快照").font = HF; ws.merge_cells(start_row=LAY["stl_title"], start_column=1, end_row=LAY["stl_title"], end_column=11)
stl_h = ["结算单号", "渠道", "结算批次", "期间", "订单笔数", "支付金额合计", "退款合计", "补贴合计", "佣金合计", "应结算金额", "结算日期"]
for j, h in enumerate(stl_h, 1): put(ws, LAY["stl_title"] + 1, j, h, bold=True, fill=HDR)
for i, s in enumerate(SETTLES):
    row = LAY["stl_s"] + i
    for j, v in enumerate([s["id"], s["ch_name"], s["batch"], s["period"], s["orders"],
                           f2(s["gmv"]), f2(s["refund"]), f2(s["subsidy"]), f2(s["comm"]), f2(s["net"]), s["date"]], 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j in (4, 11) else INT if j == 5 else NUM2 if 6 <= j <= 10 else None)
# 六、发票开具快照
ws.cell(LAY["inv_title"], 1, "六、发票开具快照").font = HF; ws.merge_cells(start_row=LAY["inv_title"], start_column=1, end_row=LAY["inv_title"], end_column=7)
inv_h = ["发票号", "渠道", "SKU编码", "开票日期", "开票金额", "发票类型", "状态"]
for j, h in enumerate(inv_h, 1): put(ws, LAY["inv_title"] + 1, j, h, bold=True, fill=HDR)
for i, x in enumerate(INVOICES):
    row = LAY["inv_s"] + i
    for j, v in enumerate([x["id"], x["ch_name"], x["sku"], x["date"], f2(x["amount"]), x["typ"], x["status"]], 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 4 else NUM2 if j == 5 else None)
# 七、入账明细快照
ws.cell(LAY["ent_title"], 1, "七、入账明细快照").font = HF; ws.merge_cells(start_row=LAY["ent_title"], start_column=1, end_row=LAY["ent_title"], end_column=8)
ent_h = ["入账单号", "订单号", "渠道", "SKU编码", "入账日期", "入账期间", "入账金额", "摘要"]
for j, h in enumerate(ent_h, 1): put(ws, LAY["ent_title"] + 1, j, h, bold=True, fill=HDR)
for i, e in enumerate(ENTRIES):
    row = LAY["ent_s"] + i
    for j, v in enumerate([e["id"], e["order"], e["ch_name"], e["sku"], e["date"], e["period"], f2(e["amount"]), e["memo"]], 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 5 else NUM2 if j == 7 else None)
autowidth(ws, [18, 10, 12, 12, 10, 13, 11, 11, 11, 12, 20, 13, 10, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A46"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验说明").font = TF; ws.merge_cells("A1:D1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
NR = f"{TJA}!$N${RECON_S}:$N${RECON_E}"
stats_rows = [
    ("渠道数", f"=COUNTA({B}$B${LAY['ch_s']}:$B${LAY['ch_e']})", 5, "渠道主数据"),
    ("SKU数", f"=COUNTA({B}$A${LAY['sku_s']}:$A${LAY['sku_e']})", 24, "SKU主数据"),
    ("对账单元格数", f"=COUNTA({TJA}!$A${RECON_S}:$A${RECON_E})", 120, "5×24全覆盖"),
    ("订单总数", f"=COUNTA({ORD['id']})", N_ORD, "订单流水快照"),
    ("10月订单数", f"=COUNTIFS({ORD['period']},\"2026-10\")", len(OCT_ORDERS), "归属期=2026-10"),
    ("退款单数", f"=COUNTA({REF['id']})", N_REF, "退款单快照"),
    ("重复退款订单数", f"=COUNTIFS({ORD['dupf']},1)", len(dup_orders), "订单侧重复标记"),
    ("入账分录数", f"=COUNTA({ENT['id']})", N_ENT, "入账明细快照"),
    ("结算单数", f"=COUNTA({STL['id']})", N_STL, "结算单快照"),
    ("发票数", f"=COUNTA({INV['id']})", N_INV, "发票快照"),
    ("差异单元格数", f"=COUNTA({TJA}!$A${RECON_S}:$A${RECON_E})-COUNTIF({NR},\"无差异\")", len(DIFF_CELLS), "类型≠无差异"),
    ("漏入账格数", f'=COUNTIF({NR},"漏入账")', T_CNT["漏入账"], "差异分类"),
    ("跨期收入格数", f'=COUNTIF({NR},"跨期收入")', T_CNT["跨期收入"], "差异分类"),
    ("重复退款格数", f'=COUNTIF({NR},"重复退款")', T_CNT["重复退款"], "差异分类"),
    ("补贴错配格数", f'=COUNTIF({NR},"补贴错配")', T_CNT["补贴错配"], "差异分类"),
    ("归因勾稽差", f"=ROUND(SUM({TJA}!$G${RECON_S}:$G${RECON_E})-(SUM({TJA}!$I${RECON_S}:$I${RECON_E})+SUM({TJA}!$J${RECON_S}:$J${RECON_E})-SUM({TJA}!$K${RECON_S}:$K${RECON_E})+SUM({TJA}!$L${RECON_S}:$L${RECON_E})-SUM({TJA}!$M${RECON_S}:$M${RECON_E})),2)", 0.0, "五列分解合计=差异净额"),
    ("发票勾稽差", f"=ROUND(SUM({INV['amount']})-SUM({TJA}!$F${RECON_S}:$F${RECON_E}),2)", 0.0, "发票=入账口径"),
    ("更正闭合差", f"=ROUND(SUM({TJA}!$F${RECON_S}:$F${RECON_E})+SUM({TJA}!$G${RECON_S}:$G${RECON_E})-SUM({TJA}!$E${RECON_S}:$E${RECON_E}),2)", 0.0, "更正后入账=订单口径"),
    ("结算不一致批次", f'=COUNTIF({TJS}!$I${STLREC_S}:$I${STLREC_S + N_STL - 1},"不一致")', 0, "平台侧勾稽"),
]
for i, (name, fml, exp, note) in enumerate(stats_rows, 4):
    put(ws, i, 1, name, bold=True); put(ws, i, 2, (fml, exp)); put(ws, i, 3, exp); put(ws, i, 4, note)
notes = ["勾稽要求：订单/退款/结算/发票/入账五套台账交叉勾稽；分项合计=合计；所有差异必须可定位。",
         "订单口径应确认收入=支付+平台补贴−平台佣金−退款，按支付当月归属；入账口径按入账日期归属月。",
         "差异类型互斥归类：单格仅归一类；归因分解五列合计=差异额，勾稽差为0。",
         "更正后入账口径=订单口径应确认收入；更正清单19格覆盖全部差异，合计=差异净额。",
         "本报告基准日2026-11-06，覆盖2026-10常规月结全量5渠道×24SKU；期后入账已纳入跨期判定。"]
for k, n in enumerate(notes, 4 + len(stats_rows) + 1):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=4)
autowidth(ws, [22, 16, 14, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "月度收入核验报告.xlsx")
save_cached(wb, out)
print("saved", out)

# ---------- stats.json ----------
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "period": PERIOD,
 "channels": len(CHANNELS), "skus": len(SKUS), "cells": len(RECON),
 "orders_total": N_ORD, "orders_oct": len(OCT_ORDERS), "orders_sep": len(SEP_ORDERS),
 "orders_nov": len(NOV_ORDERS), "refunds": N_REF, "entries": N_ENT,
 "settlements": N_STL, "invoices": N_INV,
 "anomalies": {
   "miss_orders": len(miss_orders), "miss_amount": float(sum((o["net"] for o in miss_orders), D("0"))),
   "late_orders": len(late_orders), "late_amount": float(sum((o["net"] for o in late_orders), D("0"))),
   "early_orders": len(early_orders), "early_amount": float(sum((o["net"] for o in early_orders), D("0"))),
   "dup_orders": len(dup_orders), "dup_amount": float(sum((o["refund"] for o in dup_orders), D("0"))),
   "subsidy_pairs": len(sub_pairs), "subsidy_amount": float(sum((p["amt"] for p in sub_pairs), D("0")))},
 "diff_cells": len(DIFF_CELLS),
 "type_counts": {t: CNT_TYPE[t] for t in ("漏入账", "跨期收入", "重复退款", "补贴错配", "无差异", "待核查")},
 "type_amounts": {t: {c: float(SUM[t][c]) for c in ("I", "J", "K", "L", "M")} for t in T_CNT},
 "grand_A": float(GRAND_A), "grand_B": float(GRAND_B), "grand_diff": float(GRAND_DIFF),
 "corrected_revenue": float(GRAND_A),
 "per_cell": [{"ch": r["ch"], "ch_name": r["ch_name"], "sku": r["sku"], "sku_name": r["sku_name"],
   "orders_oct": r["orders_oct"], "A": float(r["A"]), "B": float(r["B"]), "diff": float(r["diff"]),
   "rate": r["rate"], "I": float(r["I"]), "J": float(r["J"]), "K": float(r["K"]),
   "L": float(r["L"]), "M": float(r["M"]), "ctype": r["ctype"]} for r in RECON],
 "anomaly_detail": [{"type": lr[0], "ch": lr[1], "sku": lr[2], "doc": lr[4], "date": lr[5].isoformat(),
   "amount": float(lr[6][1]), "direction": lr[7]} for lr in loc_rows],
 "attachments": ["附件01_收入核验任务书与口径规则.xlsx", "附件02_渠道与SKU主数据.xlsx",
   "附件03_订单流水与退款台账.xlsx", "附件04_平台结算单与发票台账.xlsx", "附件05_财务入账台账.xlsx"],
 "deliverable": "月度收入核验报告.xlsx",
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")
