#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037534777184041 棉朵BloomBaby 双11大促收入专项核验（3阵地×18大促SKU，2026-11-01~15）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random
from collections import Counter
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

TID = "7709037534777184041"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PROMO_NAME = "2026年双11大促"
WINDOW_START, WINDOW_END = date(2026, 11, 1), date(2026, 11, 15)
PEAK_START, PEAK_END = date(2026, 11, 10), date(2026, 11, 12)   # 峰值三日（11-11双十一当日±1）
BATCH1_END = date(2026, 11, 7)                                # 结算批次一=11-01~11-07，批次二=11-08~11-15
REPORT_DATE = date(2026, 11, 20)                              # 核验报告基准日：窗口与结算均已关闭
CHANNELS = ["天猫", "京东", "抖音"]
CHN_CODE = {"天猫": "TM", "京东": "JD", "抖音": "DY"}
SUBSIDY_TYPES = ["平台消费券", "直播补贴"]
ORDER_TYPES = ["现货", "预售定金", "预售尾款"]
DEPOSIT_RATE = D0 = Decimal("0.20")                          # 预售定金比例20%
# 优惠费率（附件02规则口径；金额=ROUND(商品金额×费率,2)）
CPN_RATE = {"天猫": Decimal("0.08"), "京东": Decimal("0.06"), "抖音": Decimal("0.05")}
STR_RATE = {"天猫": Decimal("0.05"), "京东": Decimal("0.04"), "抖音": Decimal("0.06")}
LIVE_RATE = Decimal("0.06")                                  # 直播补贴率（仅抖音直播来源）
FULL_RATE, FULL_MIN, FULL_CAP = Decimal("0.03"), Decimal("200.00"), Decimal("25.00")
STORE_ZERO_P, LIVE_P = 0.12, 0.55                            # 店铺券缺失概率 / 抖音直播来源概率
DIFF_TOL = Decimal("0.005")                                  # 分摊差异判定界（元）
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def f2(x): return float(money(x))
def ser(d): return float(to_excel(d))
def p6(x): return f"{float(x)*100:.6f}%"

# ---------- SKU 主数据（18个大促SKU；预售6个） ----------
# code, name, category, list_price, promo_price, presale
SKU_ROWS = [
 ("SNF-01","婴幼儿配方奶粉3段 800g罐装","奶粉",379.00,319.00,True),
 ("SNF-02","婴幼儿配方奶粉2段 900g罐装","奶粉",329.00,279.00,True),
 ("SNF-03","幼儿配方奶粉4段 800g罐装","奶粉",359.00,299.00,True),
 ("SNF-04","婴儿高铁米粉 225g盒装","辅食",79.00,59.00,False),
 ("DP-01","弹力贴身纸尿裤XL码 76片","纸尿裤",219.00,169.00,True),
 ("DP-02","透气纸尿裤M码 68片","纸尿裤",189.00,139.00,False),
 ("DP-03","护臀修护霜 50g","纸尿裤",99.00,79.00,False),
 ("WW-01","纯水婴儿湿巾 80抽×6包","湿巾",69.90,49.90,False),
 ("WW-02","温和婴儿洗发沐浴露 500ml","洗护",139.00,109.00,False),
 ("WW-03","婴儿润肤乳 200ml","洗护",109.00,85.00,False),
 ("WW-04","婴儿洗衣液 2L","洗护",119.00,89.00,False),
 ("BF-01","防胀气宽口径奶瓶 240ml","喂养器具",139.00,99.00,True),
 ("BF-02","婴儿硅胶安抚奶嘴 0-6月","喂养器具",49.00,35.00,False),
 ("BF-03","吸盘辅食碗套装 3件","喂养器具",79.00,55.00,False),
 ("BF-04","多功能辅食料理机","喂养器具",459.00,329.00,True),
 ("AC-01","婴儿学步防滑鞋 2双装","童装鞋履",209.00,149.00,False),
 ("AC-02","纯棉婴儿连体衣 3件装","童装",179.00,129.00,False),
 ("AC-03","婴儿纱布浴巾 2条装","寝具",99.00,69.00,False),
]
SKUS = []
for code,name,cat,lp,pp,pre in SKU_ROWS:
    dep = money(D(pp)*DEPOSIT_RATE) if pre else None
    SKUS.append(dict(code=code,name=name,cat=cat,list=D(lp),promo=D(pp),presale=pre,
                     deposit=dep,balance=money(D(pp)-dep) if pre else None))
SKU_BY_CODE = {s["code"]: s for s in SKUS}
assert len(SKUS) == 18 and len(SKU_BY_CODE) == 18
PRESALE_SKUS = [s for s in SKUS if s["presale"]]
SPOT_SKUS = [s for s in SKUS if not s["presale"]]
assert len(PRESALE_SKUS) == 6 and len(SPOT_SKUS) == 12

# ---------- 支付日期加权池 ----------
def wpool(spec):
    return [(WINDOW_START+timedelta(days=i-1) if False else d, w) for d,w in spec]
# 预售定金支付日：10-25~10-31（跨期）+11-01~11-03（窗口内）
DEPOSIT_POOL = [(date(2026,10,25)+timedelta(days=i),1) for i in range(7)] + \
               [(date(2026,11,1)+timedelta(days=i),1) for i in range(3)]
# 尾款支付日池：窗口内集中11-10~11-12，少量延至11-16~11-20（跨期）
BAL_POOL = [(date(2026,11,1)+timedelta(days=i),3) for i in range(7)] + [
    (date(2026,11,8),4),(date(2026,11,9),5),(date(2026,11,10),9),(date(2026,11,11),13),
    (date(2026,11,12),9),(date(2026,11,13),5),(date(2026,11,14),3),(date(2026,11,15),2),
    (date(2026,11,16),1),(date(2026,11,17),1),(date(2026,11,18),1),(date(2026,11,19),1),(date(2026,11,20),1)]
# 现货支付日池：11-01~11-15峰值加权，少量11-16~11-20
SPOT_POOL = [(date(2026,11,1)+timedelta(days=i),3) for i in range(7)] + [
    (date(2026,11,8),5),(date(2026,11,9),6),(date(2026,11,10),9),(date(2026,11,11),13),
    (date(2026,11,12),9),(date(2026,11,13),5),(date(2026,11,14),3),(date(2026,11,15),2),
    (date(2026,11,16),1),(date(2026,11,17),1),(date(2026,11,18),1),(date(2026,11,19),1),(date(2026,11,20),1)]
QTY_W = [(1,0.60),(2,0.30),(3,0.10)]

def wpick(pool, rng):
    total = sum(w for _,w in pool); x = rng.uniform(0,total); acc = 0.0
    for d,w in pool:
        acc += w
        if x <= acc: return d
    return pool[-1][0]
def wqty(rng):
    x = rng.random()
    if x < 0.60: return 1
    if x < 0.90: return 2
    return 3
def batch_of(pay):
    if WINDOW_START <= pay <= BATCH1_END: return "批次一"
    if date(2026,11,8) <= pay <= WINDOW_END: return "批次二"
    return "跨期"
def in_window(pay): return WINDOW_START <= pay <= WINDOW_END
def in_peak(pay): return PEAK_START <= pay <= PEAK_END

# ---------- 订单行生成 ----------
rng = random.Random(20261111)
ORDERS = []
_seq = {c:0 for c in CHANNELS}
_yb = [0]
def order_no(chn, pay):
    _seq[chn] += 1
    return f'{CHN_CODE[chn]}-{pay:%Y%m%d}-{_seq[chn]:04d}'

def discounts(chn, amount, live_ok):
    p = money(amount * CPN_RATE[chn])
    s = D("0.00") if rng.random() < STORE_ZERO_P else money(amount * STR_RATE[chn])
    f = money(min(amount * FULL_RATE, FULL_CAP)) if amount >= FULL_MIN else D("0.00")
    lv = money(amount * LIVE_RATE) if live_ok else D("0.00")
    return p, s, f, lv

def add_line(chn, sku, otype, grp, od, pay, qty, unit, deposit=False):
    amount = money(unit * qty)
    if deposit:
        p,s,f,lv = D("0.00"),D("0.00"),D("0.00"),D("0.00"); live = "否"
    else:
        live = "是" if (chn == "抖音" and rng.random() < LIVE_P) else "否"
        p,s,f,lv = discounts(chn, amount, live == "是")
    net_calc = money(amount - p - s - f - lv)
    o = dict(oid=order_no(chn,pay), chn=chn, code=sku["code"], sname=sku["name"], cat=sku["cat"],
             otype=otype, grp=grp, od=od, pay=pay, qty=qty, amount=amount,
             p=p, s=s, f=f, lv=lv, live=live, net=net_calc, net_calc=net_calc,
             batch=batch_of(pay), sync="已同步")
    ORDERS.append(o)
    return o

for chn in CHANNELS:
    for sku in SKUS:
        if sku["presale"]:
            for _ in range(rng.randint(4,6)):
                _yb[0] += 1; grp = f"YB-{_yb[0]:05d}"
                dep_pay = wpick(DEPOSIT_POOL, rng)
                bal_pay = wpick(BAL_POOL, rng)
                qty = wqty(rng)
                add_line(chn, sku, "预售定金", grp, dep_pay, dep_pay, qty, sku["deposit"], deposit=True)
                live_ok_placeholder = None
                add_line(chn, sku, "预售尾款", grp, dep_pay, bal_pay, qty, sku["balance"])
        else:
            for _ in range(rng.randint(8,12)):
                pay = wpick(SPOT_POOL, rng)
                od = pay - timedelta(days=rng.randint(0,2))
                add_line(chn, sku, "现货", "—", od, pay, wqty(rng), sku["promo"])

ORDERS.sort(key=lambda o: (o["pay"], o["oid"]))
for o in ORDERS:
    o["window"] = in_window(o["pay"]); o["peak"] = in_peak(o["pay"])
WIN = [o for o in ORDERS if o["window"]]; CROSS = [o for o in ORDERS if not o["window"]]
assert len(ORDERS) > 400 and len(WIN) > 300

# ---------- 注入1：优惠分摊错误（券后实收与复算不符，10行） ----------
cand = [o for o in ORDERS if o["window"] and o["otype"] != "预售定金"]
rng.shuffle(cand)
ERR_OIDS, nerr = set(), 0
for o in cand:
    if nerr >= 10: break
    for dlt in (o["f"], -o["s"], D("8.00"), D("-5.00"), D("5.00"), D("12.00"), D("-12.00")):
        new = money(o["net"] + dlt)
        if new != o["net"] and D("0.00") < new < o["amount"]:
            o["net"] = new; ERR_OIDS.add(o["oid"]); nerr += 1; break
assert nerr == 10, nerr

# ---------- 注入2：峰值订单漏同步（峰值三日12行+非峰值4行） ----------
unsynced = []
for d in (PEAK_START, PEAK_START+timedelta(days=1), PEAK_START+timedelta(days=2)):
    grp = [o for o in ORDERS if o["peak"] and o["pay"] == d and o["sync"] == "已同步"
           and o["otype"] != "预售定金"]
    take = min(4, len(grp)); unsynced += rng.sample(grp, take)
nonpeak = [o for o in ORDERS if o["window"] and not o["peak"] and o["sync"] == "已同步"
           and o["otype"] != "预售定金"]
unsynced += rng.sample(nonpeak, 4)
for o in unsynced: o["sync"] = "未同步"
PEAK_UNS = [o for o in ORDERS if o["peak"] and o["sync"] == "未同步"]
NONPEAK_UNS = [o for o in ORDERS if o["window"] and not o["peak"] and o["sync"] == "未同步"]
assert len(PEAK_UNS) == 12 and len(NONPEAK_UNS) == 4

# ---------- 退款冲减记录（含重复冲减注入） ----------
eligible = [o for o in ORDERS if o["window"] and o["otype"] != "预售定金"]
REFUNDS = []
_rsn = [0]
def add_refund(o, dup_of=None):
    _rsn[0] += 1
    ratio = rng.choice([D("0.30"),D("0.50"),D("0.70"),D("1.00")])
    ramt = money(o["net"] * ratio)
    rsub = money((o["p"] + o["lv"]) * ratio)
    rdate = o["pay"] + timedelta(days=rng.randint(1,10))
    if rdate > WINDOW_END: rdate = WINDOW_END
    if dup_of is not None:
        rdate = min(WINDOW_END, dup_of["rdate"] + timedelta(days=rng.randint(1,3)))
        ramt, rsub = dup_of["ramt"], dup_of["rsub"]
    rec = dict(rid=f'TU-{rdate:%Y%m%d}-{_rsn[0]:04d}', oid=o["oid"], code=o["code"],
               chn=o["chn"], ramt=ramt, rsub=rsub, rdate=rdate, status="已完成",
               dup=1 if dup_of is not None else 0)
    REFUNDS.append(rec); return rec

for o in eligible:
    if rng.random() < 0.09:
        add_refund(o)
REFUNDS.sort(key=lambda r: (r["rdate"], r["rid"]))
# 重复冲减：6笔同一原订单第二笔扣减（退款日期更晚→行序在后→序号=2）
dup_pool = [r for r in REFUNDS if not r["dup"]]
rng.shuffle(dup_pool)
for r in dup_pool[:6]:
    host = next(o for o in ORDERS if o["oid"] == r["oid"])
    add_refund(host, dup_of=r)   # add_refund 内部已 append 至 REFUNDS
REFUNDS = sorted(REFUNDS, key=lambda r: (r["rdate"], r["rid"]))
DUP_RECS = [r for r in REFUNDS if r["dup"] == 1]
assert len(DUP_RECS) == 6
OID_SET = {o["oid"] for o in ORDERS}
assert all(r["oid"] in OID_SET for r in REFUNDS)
# 序号口径复算（与交付物COUNTIF expanding range一致）
from collections import defaultdict
_seen = defaultdict(int)
for r in REFUNDS:
    _seen[r["oid"]] += 1; r["seq"] = _seen[r["oid"]]
assert all((r["seq"] > 1) == (r["dup"] == 1) for r in REFUNDS)

# ---------- 平台结算批次（阵地×补贴类型×批次） ----------
SETTLEMENTS = []
_sqn = [0]
DEFECT_SETTLE = {("抖音","直播补贴","批次二"): D("0.00"),      # 未结算
                 ("天猫","平台消费券","批次二"): D("0.60"),    # 部分结算60%
                 ("京东","平台消费券","批次一"): D("0.80")}    # 部分结算80%
for chn in CHANNELS:
    for typ in SUBSIDY_TYPES:
        for bno, bspan in (("批次一",(WINDOW_START,BATCH1_END)),("批次二",(date(2026,11,8),WINDOW_END))):
            col = "p" if typ == "平台消费券" else "lv"
            due = money(sum((o[col] for o in ORDERS if o["chn"]==chn and o["batch"]==bno
                             and o["window"] and o[col] > 0), D("0.00")))
            # due must equal sum over batch lines (batch already implies window for 批次一/二)
            if due <= 0: continue
            frac = DEFECT_SETTLE.get((chn,typ,bno), D("1.00"))
            paid = money(due * frac) if frac > 0 else D("0.00")
            status = "已结算" if paid == due else ("未结算" if paid == 0 else "部分结算")
            sdate = date(2026,11,8) if bno == "批次一" else date(2026,11,16)
            _sqn[0] += 1
            SETTLEMENTS.append(dict(sid=f'JS-{CHN_CODE[chn]}-{typ[:2]}-{bno[-1]}',
                chn=chn, typ=typ, batch=bno, due=due, paid=paid, status=status, sdate=sdate))
assert len(SETTLEMENTS) == 8, len(SETTLEMENTS)
# 结算应结算合计 = 窗口内平台补贴合计（勾稽）
SETTLE_DUE_TOTAL = sum((s["due"] for s in SETTLEMENTS), D("0.00"))
ORDER_SUBSIDY_WIN = money(sum((o["p"]+o["lv"] for o in WIN), D("0.00")))
assert SETTLE_DUE_TOTAL == ORDER_SUBSIDY_WIN, (SETTLE_DUE_TOTAL, ORDER_SUBSIDY_WIN)

# ---------- 汇总指标（python侧，与交付物公式同口径） ----------
def S(key, rows=None): return money(sum((o[key] for o in (rows or WIN)), D("0.00")))
GM_WIN   = S("amount"); NR_REC_WIN = S("net"); NR_CAL_WIN = S("net_calc")
PC_WIN = S("p"); SC_WIN = S("s"); MJ_WIN = S("f"); ZB_WIN = S("lv")
SUB_WIN = money(PC_WIN + ZB_WIN)
ERR_FLAG = [o for o in ORDERS if abs(o["net"] - o["net_calc"]) > DIFF_TOL]
ERR_ABS  = money(sum((abs(o["net"]-o["net_calc"]) for o in ERR_FLAG), D("0.00")))
ERR_NET  = money(sum((o["net"]-o["net_calc"] for o in ERR_FLAG), D("0.00")))
UNSYN_ALL = [o for o in ORDERS if o["sync"] == "未同步"]
UNSYN_PEAK_AMT = money(sum((o["net_calc"]+o["p"]+o["lv"] for o in PEAK_UNS), D("0.00")))
UNSYN_ALL_AMT  = money(sum((o["net_calc"]+o["p"]+o["lv"] for o in UNSYN_ALL), D("0.00")))
REF_AMT  = money(sum((r["ramt"] for r in REFUNDS), D("0.00")))
REF_SUB  = money(sum((r["rsub"] for r in REFUNDS), D("0.00")))
DUP_AMT  = money(sum((r["ramt"]+r["rsub"] for r in DUP_RECS), D("0.00")))
CROSS_AMT = money(sum((o["net_calc"]+o["p"]+o["lv"] for o in CROSS), D("0.00")))
NET_REVENUE = money(NR_CAL_WIN + SUB_WIN - REF_AMT - REF_SUB)
SETTLE_SHORT = money(sum((s["due"]-s["paid"] for s in SETTLEMENTS), D("0.00")))
SETTLE_PAID_T = money(sum((s["paid"] for s in SETTLEMENTS), D("0.00")))
N_SETTLE_SHORT = sum(1 for s in SETTLEMENTS if s["due"]-s["paid"] > DIFF_TOL)
# 断言：计数闭合
assert len(ERR_FLAG) == 10 == len(ERR_OIDS)
assert len(PEAK_UNS) == 12 and len(NONPEAK_UNS) == 4 and len(UNSYN_ALL) == 16
assert len(DUP_RECS) == 6
assert len(REFUNDS) == len([r for r in REFUNDS if not r["dup"]]) + 6
# 金额勾稽差=0（python侧）
assert money(NR_REC_WIN - NR_CAL_WIN) == ERR_NET
assert money(GM_WIN - PC_WIN - SC_WIN - MJ_WIN - ZB_WIN - NR_CAL_WIN) == 0  # 复算口径恒等
assert money(NET_REVENUE - (NR_CAL_WIN + SUB_WIN - REF_AMT - REF_SUB)) == 0
# SKU/阵地/批次一致性
assert all(o["code"] in SKU_BY_CODE for o in ORDERS)
assert all((o["batch"] in ("批次一","批次二")) == o["window"] for o in ORDERS)
assert all((o["lv"] > 0) == (o["live"] == "是" and o["chn"] == "抖音") for o in ORDERS if o["otype"] != "预售定金")
for o in ORDERS:
    if o["otype"] == "预售定金":
        assert o["p"] == o["s"] == o["f"] == o["lv"] == 0 and o["net"] == o["amount"]
# 预售配对完整：每个尾款行都有同组定金行
_dep = {(o["grp"],o["chn"],o["code"]) for o in ORDERS if o["otype"]=="预售定金"}
_bal = {(o["grp"],o["chn"],o["code"]) for o in ORDERS if o["otype"]=="预售尾款"}
assert _dep == _bal and len(_dep) > 0
print("orders=",len(ORDERS),"window=",len(WIN),"cross=",len(CROSS))
print("refunds=",len(REFUNDS),"dups=",len(DUP_RECS),"settlements=",len(SETTLEMENTS))
print("err_lines=",len(ERR_FLAG),"unsynced=",len(UNSYN_ALL),"peak_unsynced=",len(PEAK_UNS))
print("GM=",GM_WIN,"NR_calc=",NR_CAL_WIN,"NR_rec=",NR_REC_WIN,"subsidy=",SUB_WIN)
print("refund=",REF_AMT,"clawback=",REF_SUB,"net=",NET_REVENUE,"cross=",CROSS_AMT)
print("settle_due=",SETTLE_DUE_TOTAL,"settle_paid=",SETTLE_PAID_T,"short=",SETTLE_SHORT)
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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

# ---------- 附件01：大促收入核验任务书与口径规则 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验任务书",f"{ENTITY} · {PROMO_NAME}收入专项核验任务书",
 ["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）电商收入核算条线"],
 ["核验对象",f"{PROMO_NAME}窗口（{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}）3个阵地（天猫/京东/抖音）×18个大促SKU的订单行收入"],
 ["核验性质","大促专项核验：订单行流水、平台结算批次、退款冲减记录三方勾稽，识别四类收入差错并输出更正依据"],
 ["报告基准日",REPORT_DATE.isoformat()],
 ["覆盖机制","预售定金、预售尾款、现货销售、平台消费券、店铺券、直播补贴、满减分摊、大促退货退款"],
 ["输出","大促收入核验报告.xlsx（阵地日核验、SKU阵地核验、缺陷识别、勾稽复算、统计闭合）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],
 [26,110])
sheet_table(wb,"收入确认口径",f"{ENTITY} · 收入确认与拆分口径",["口径项","规则","说明"],[
 ["确认期间","订单行以支付日期判定归属期；支付日期∈[2026-11-01,2026-11-15]为大促窗口内，窗口外为跨期","下单日期仅作追溯参考，不作为确认期间依据"],
 ["预售定金","预售定金行商品金额=定金金额（大促价×20%×数量），不设任何优惠，支付日多在10月下旬属跨期","定金在尾款支付前不产生平台补贴结算"],
 ["预售尾款","预售尾款行商品金额=（大促价−定金单价）×数量，优惠四项适用，支付日集中在11-10~11-12","与定金行经预售组号关联，同组两行分别确认"],
 ["券后实收","券后实收=商品金额−平台消费券−店铺券−满减分摊−直播补贴","顾客实付净额；账面值与复算值差异即分摊差错"],
 ["平台补贴","平台补贴=平台消费券+直播补贴（平台侧承担优惠），商家让利=店铺券+满减分摊","平台补贴产生平台结算义务，商家让利不产生"],
 ["结算批次","窗口内订单按支付日期分两批结算：批次一=11-01~11-07，批次二=11-08~11-15；窗口外为跨期","结算台账按阵地×补贴类型×批次登记应结算/已结算"],
 ["退款冲减","退款冲减记录按原订单号归集，退款金额抵减券后实收口径收入，补贴回补金额抵减平台补贴口径收入","同一原订单号仅允许一笔有效退款冲减"],
 ["跨期确认","支付日期在窗口外的订单行（10月定金、11-16后尾款/现货）不计入大促窗口收入，其净额列示为跨期确认金额","跨期部分的补贴在下期结算，本期不核"],
 ["金额精度","Decimal计算，金额ROUND_HALF_UP保留2位小数；比率/占比保留6位小数","所有勾稽差必须为0.00"],
 ["同步状态","订单行结算同步状态∈{已同步,未同步}；未同步行的收入尚未进入财务账，按漏同步缺陷口径处理","峰值漏同步仅认定支付日期∈[2026-11-10,2026-11-12]的未同步行"]],
 [18,52,72])
sheet_table(wb,"缺陷判定规则",f"{ENTITY} · 四类收入差错判定规则",["缺陷类型","判定条件","计数口径","金额口径"],[
 ["优惠分摊错误","订单行账面券后实收≠商品金额−平台消费券−店铺券−满减分摊−直播补贴（绝对差>0.005元）","按订单行计数","差错金额=各行|账面−复算|合计；净差异=Σ(账面−复算)"],
 ["补贴未结算","结算批次台账中已结算金额<应结算金额（含未结算、部分结算）","按结算批次记录计数","未结算金额=Σ(应结算−已结算)"],
 ["退款重复冲减","同一原订单号出现2笔及以上退款冲减记录（按退款日期最早一笔为有效）","按多余记录笔数计数","重复冲减金额=多余记录的退款金额+补贴回补金额合计"],
 ["峰值订单漏同步","支付日期∈[2026-11-10,2026-11-12]且结算同步状态=未同步","按订单行计数","漏同步金额=该等订单行复算券后实收+平台补贴合计"],
 ["非峰值未同步","支付日期在窗口内但不在峰值三日且同步状态=未同步","单独列示，不计入峰值漏同步","同口径金额列示备查"]],
 [16,64,30,56])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合与勾稽口径",["项目","口径","闭合要求"],[
 ["订单行覆盖","3阵地×18SKU全量订单行","逐项判定=订单行总数"],
 ["期间复算","窗口内行+跨期行=订单行总数","两分量合计=总数"],
 ["阵地闭合","3阵地订单行数/金额合计=总计","逐项判定=3行"],
 ["SKU闭合","18SKU×3阵地=54格窗口内核验","格数合计=54"],
 ["阵地日闭合","3阵地×15天=45行日核验","行数合计=45"],
 ["结算闭合","8条结算批次记录=3阵地×补贴类型有效组合","应结算合计=窗口内平台补贴合计，差=0"],
 ["退款闭合","退款记录=有效记录+重复记录","原单存在标记全部=1"],
 ["收入勾稽","复算券后实收+平台补贴−退款−回补=净确认收入","分项合计=净收入，差=0"],
 ["差错闭合","四类缺陷计数/金额与底稿标记一致","勾稽差=0.00"]],
 [18,52,60])
wb.save(os.path.join(ATT,"附件01_大促收入核验任务书与口径规则.xlsx"))

# 附件02：大促商品阵地与优惠规则台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU台账",f"{ENTITY} · 18个大促SKU主数据",
 ["SKU编码","SKU名称","品类","标价（元）","大促价（元）","是否预售","预售定金单价（元）","预售尾款单价（元）"],
 [[s["code"],s["name"],s["cat"],f2(s["list"]),f2(s["promo"]),"是" if s["presale"] else "否",
   f2(s["deposit"]) if s["deposit"] else "—", f2(s["balance"]) if s["balance"] else "—"] for s in SKUS],
 [12,34,10,12,12,10,16,16],{4:NUM2,5:NUM2,7:NUM2,8:NUM2},
 ["预售SKU定金单价=大促价×20%（ROUND_HALF_UP），尾款单价=大促价−定金单价；非预售SKU无定金/尾款拆分。"])
sheet_table(wb,"优惠与补贴规则",f"{ENTITY} · 大促优惠机制与承担方",["优惠项","承担方","适用范围","核销口径"],[
 ["平台消费券","平台","3阵地全部订单行（预售定金除外）","按订单行商品金额核销，平台侧形成补贴结算义务"],
 ["店铺券","商家（棉朵）","3阵地全部订单行（预售定金除外），部分订单不设店铺券","商家让利，抵减券后实收，不产生平台结算"],
 ["直播补贴","平台","抖音阵地直播来源订单","平台补贴，计入平台补贴应结算"],
 ["满减分摊","商家（棉朵）","单笔商品金额达到满减门槛的订单行","大促满减按商品金额比例分摊至订单行，商家让利"],
 ["预售定金","顾客预付","6个预售SKU","定金=大促价×20%，不设优惠，支付日在10-25~11-03"],
 ["预售尾款","顾客尾付","6个预售SKU","尾款=大促价−定金，适用全部优惠，支付日集中11-10~11-12"]],
 [14,20,44,72])
sheet_table(wb,"阵地与结算规则",f"{ENTITY} · 3阵地结算与同步规则",["阵地","平台标识","补贴类型承接","结算批次","同步要求"],[
 ["天猫","天猫大促会场","平台消费券","批次一11-01~07/批次二11-08~15","支付当日同步财务"],
 ["京东","京东大促会场","平台消费券","批次一11-01~07/批次二11-08~15","支付当日同步财务"],
 ["抖音","抖音直播大促","平台消费券+直播补贴","批次一11-01~07/批次二11-08~15","支付当日同步财务"],
 ["全部","—","店铺券/满减分摊为商家让利","不进入平台结算","—"],
 ["全部","—","跨期订单（支付日在窗口外）","下期结算，本期列示跨期确认","—"]],
 [10,16,44,34,32])
sheet_table(wb,"口径说明",f"{ENTITY} · 台账口径",["字段","说明"],[
 ["商品金额","订单行计费基数=单价×数量；现货/尾款按大促价，定金按定金单价"],
 ["四项优惠","平台消费券、店铺券、满减分摊、直播补贴，预售定金行四项均为0"],
 ["券后实收","账面值=商品金额−四项优惠合计；与复算值不一致即分摊差错"],
 ["平台补贴","平台消费券+直播补贴，应结算口径=窗口内订单行对应部分按批次结算"],
 ["结算批次","批次一覆盖11-01~11-07支付订单，批次二覆盖11-08~11-15支付订单"],
 ["同步状态","已同步=订单行已进入财务入账；未同步=平台侧已支付但财务未同步"],
 ["预售组号","同组定金行与尾款行共享组号，用于配对核验"],
 ["金额单位","人民币元，Decimal+ROUND_HALF_UP保留2位"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_大促商品阵地与优惠规则台账.xlsx"))

# 附件03：大促订单行流水
wb=openpyxl.Workbook(); wb.remove(wb.active)
ORD_HDR = ["订单号","SKU编码","SKU名称","品类","阵地","订单类型","预售组号","下单日期","支付日期","数量",
           "商品金额","平台消费券","店铺券","满减分摊","直播补贴","直播来源","券后实收金额","结算批次","结算同步状态"]
ORD_FMTS = {8:"yyyy-mm-dd",9:"yyyy-mm-dd",11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,18:INT}
ord_rows = [[o["oid"],o["code"],o["sname"],o["cat"],o["chn"],o["otype"],o["grp"],o["od"],o["pay"],o["qty"],
             f2(o["amount"]),f2(o["p"]),f2(o["s"]),f2(o["f"]),f2(o["lv"]),o["live"],f2(o["net"]),o["batch"],o["sync"]]
            for o in ORDERS]
sheet_table(wb,"订单行流水",f"{ENTITY} · {PROMO_NAME}订单行流水（{WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}及预售跨期）",
 ORD_HDR, ord_rows,
 [16,11,32,10,9,11,11,12,12,7,12,12,10,11,11,9,13,9,11], ORD_FMTS,
 ["每行=一个订单行收款口径；预售定金/尾款经预售组号配对；支付日期在窗口外的行属跨期确认范围。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 订单行流水口径",["字段","说明"],[
 ["订单号","每订单行唯一；预售定金与尾款为两个独立订单号，经预售组号关联"],
 ["订单类型","现货/预售定金/预售尾款三类，互斥"],
 ["支付日期","收入确认期间判定唯一依据；窗口=2026-11-01~11-15"],
 ["下单日期","顾客下单日；预售尾款行的下单日期=同组定金行下单日期"],
 ["商品金额","现货/尾款=大促价×数量；定金=定金单价×数量"],
 ["四项优惠","平台消费券、店铺券、满减分摊、直播补贴；预售定金行四项均为0"],
 ["券后实收金额","账面值，核验时须与商品金额−四项优惠复算值核对"],
 ["结算批次","批次一=11-01~07支付，批次二=11-08~15支付，跨期=窗口外支付"],
 ["结算同步状态","已同步/未同步；未同步行收入未入财务账"],
 ["直播来源","是/否；仅抖音阵地有效，直播补贴仅对直播来源=是的行计提"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_大促订单行流水.xlsx"))

# 附件04：平台结算与退款回补台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
SET_HDR = ["结算单号","阵地","补贴类型","结算批次","应结算金额","已结算金额","结算状态","结算日期"]
set_rows = [[s["sid"],s["chn"],s["typ"],s["batch"],f2(s["due"]),f2(s["paid"]),s["status"],s["sdate"]] for s in SETTLEMENTS]
sheet_table(wb,"结算批次台账",f"{ENTITY} · 平台补贴结算批次台账",
 SET_HDR, set_rows,[18,9,14,10,14,14,12,12],{5:NUM2,6:NUM2,8:"yyyy-mm-dd"},
 ["应结算金额=平台侧按订单行核定的补贴；已结算金额=平台实际划付；差额即未结算补贴。"])
REF_HDR = ["退款单号","原订单号","SKU编码","阵地","退款金额","补贴回补金额","退款日期","退款状态"]
ref_rows = [[r["rid"],r["oid"],r["code"],r["chn"],f2(r["ramt"]),f2(r["rsub"]),r["rdate"],r["status"]] for r in REFUNDS]
sheet_table(wb,"退款冲减记录",f"{ENTITY} · 大促退款冲减与补贴回补记录",
 REF_HDR, ref_rows,[18,16,11,9,12,14,12,10],{5:NUM2,6:NUM2,7:"yyyy-mm-dd"},
 ["退款金额抵减券后实收口径收入；补贴回补金额=退款订单对应已结算平台补贴的等比回吐，抵减平台补贴口径收入。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 结算与退款口径",["项目","口径"],[
 ["结算范围","仅平台消费券与直播补贴产生平台结算义务；店铺券/满减分摊为商家让利不结算"],
 ["应结算金额","对应阵地×补贴类型×批次内窗口订单行的平台消费券/直播补贴合计"],
 ["已结算金额","平台实际划付补贴；小于应结算即构成补贴未结算"],
 ["结算状态","已结算=已结清；部分结算=已结算<应结算；未结算=已结算=0"],
 ["退款冲减","退款金额=顾客实退（抵减券后实收）；补贴回补=平台补贴等比回吐（抵减平台补贴）"],
 ["重复冲减","同一原订单号出现多笔退款冲减记录时，按退款日期最早一笔为有效，其余为重复冲减"],
 ["跨期补贴","支付日在窗口外订单行的补贴不在本期结算批次内，属下期结算范围"]],
 [18,100])
wb.save(os.path.join(ATT,"附件04_平台结算与退款回补台账.xlsx"))

# 附件05：缺陷核验规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"缺陷判定矩阵",f"{ENTITY} · 四类收入差错判定矩阵",
 ["缺陷类型","判定条件","数据来源","计数口径","金额口径","处置建议"],
 [["优惠分摊错误","账面券后实收≠商品金额−四项优惠合计（差>0.005元）","附件03订单行流水","按订单行计数","Σ|账面−复算|及Σ(账面−复算)","按复算值更正账面券后实收并追溯分摊规则"],
  ["补贴未结算","结算批次已结算金额<应结算金额","附件04结算批次台账","按结算批次计数","Σ(应结算−已结算)","催收未结算补贴，核对平台结算单"],
  ["退款重复冲减","同一原订单号≥2笔退款冲减记录","附件04退款冲减记录","按多余记录计数","多余记录退款+回补合计","冲销多余扣减，退款单号级核对"],
  ["峰值订单漏同步","支付日∈11-10~11-12且同步状态=未同步","附件03订单行流水","按订单行计数","复算实收+平台补贴合计","补同步财务入账并复核峰值链路"],
  ["非峰值未同步","窗口内非峰值日且同步状态=未同步","附件03订单行流水","单独列示","同口径列示","例行同步监控，不计入峰值缺陷"]],
 [16,44,20,22,34,44])
sheet_table(wb,"核验流程",f"{ENTITY} · 大促收入核验流程",["步骤","动作","输出"],[
 ["1","锁定核验口径：窗口=2026-11-01~11-15，确认期间按支付日期，预售定金/尾款经组号配对","口径基线"],
 ["2","订单行复算：券后实收=商品金额−四项优惠；平台补贴=平台券+直播补贴","复算值列"],
 ["3","阵地×日与SKU×阵地双维度汇总券后实收/补贴/退款/跨期","两级核验表"],
 ["4","结算批次核验：应结算（订单行汇总）vs已结算（结算台账）","未结算清单"],
 ["5","退款核验：原单存在性+同单多笔识别","重复冲减清单"],
 ["6","同步核验：峰值三日未同步行识别","漏同步清单"],
 ["7","四类缺陷汇总+勾稽闭合校验","核验报告"]],
 [8,72,30])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 核验统计闭合口径",["项目","口径","闭合要求"],[
 ["订单行","3阵地×18SKU全量","总数=窗口内+跨期"],
 ["阵地日","3×15=45行","合计=窗口内合计"],
 ["SKU阵地","18×3=54格","合计=窗口内合计"],
 ["结算批次","8条有效记录","应结算合计=窗口内平台补贴合计"],
 ["退款记录","有效+重复分列","原单存在标记全=1"],
 ["收入勾稽","实收+补贴−退款−回补=净收入","差=0.00"],
 ["缺陷计数","四类缺陷+非峰值未同步","与底稿标记一致"]],
 [18,52,50])
wb.save(os.path.join(ATT,"附件05_缺陷核验规则矩阵.xlsx"))
print("attachments saved")
# ---------- deliverable ----------
N_O, M_R = len(ORDERS), len(REFUNDS)
SN = "底稿快照"
def rg(col,r0,r1,sheet=SN): return f"'{sheet}'!${col}${r0}:${col}${r1}"
# 底稿快照行位（先算后写）
SKU_T, SKU_H, SKU_D0 = 6, 7, 8
ORD_T_, ORD_H, ORD_D0 = 27, 28, 29
ORD_D1 = ORD_D0 + N_O - 1
REF_T_, REF_H, REF_D0 = ORD_D1 + 3, ORD_D1 + 4, ORD_D1 + 5
REF_D1 = REF_D0 + M_R - 1
SET_T_, SET_H, SET_D0 = REF_D1 + 3, REF_D1 + 4, REF_D1 + 5
SET_D1 = SET_D0 + len(SETTLEMENTS) - 1
# 列区间（订单行 A-Y / 退款 A-L / 结算 A-J）
OC = {c: rg(c,ORD_D0,ORD_D1) for c in "ABCDEFGHIJKLMNOPQRSTUVWXY"}
RC = {c: rg(c,REF_D0,REF_D1) for c in "ABCDEFGHIJKL"}
SC = {c: rg(c,SET_D0,SET_D1) for c in "ABCDEFGHIJ"}
SKU_RG = f"'{SN}'!$A${SKU_D0}:$F${SKU_D0+17}"
WIN_DATES = [WINDOW_START+timedelta(days=i) for i in range(15)]
SERS = {d: ser(d) for d in WIN_DATES}
CHN_DAY = {(o["chn"],o["pay"]): o for o in []}  # placeholder
from collections import defaultdict
DAY_AGG = defaultdict(lambda: dict(cnt=0,gm=D("0"),p=D("0"),s=D("0"),f=D("0"),lv=D("0"),nr=D("0"),nc=D("0"),uns=0,unsamt=D("0")))
for o in ORDERS:
    if not o["window"]: continue
    a = DAY_AGG[(o["chn"],o["pay"])]
    a["cnt"]+=1; a["gm"]+=o["amount"]; a["p"]+=o["p"]; a["s"]+=o["s"]; a["f"]+=o["f"]
    a["lv"]+=o["lv"]; a["nr"]+=o["net"]; a["nc"]+=o["net_calc"]
    if o["sync"]=="未同步": a["uns"]+=1; a["unsamt"]+=o["net_calc"]+o["p"]+o["lv"]
for k in DAY_AGG: 
    for key in ("gm","p","s","f","lv","nr","nc","unsamt"): DAY_AGG[k][key]=money(DAY_AGG[k][key])
SKU_CHN = defaultdict(lambda: dict(cnt=0,gm=D("0"),nr=D("0"),nc=D("0"),p=D("0"),lv=D("0"),s=D("0"),f=D("0"),ramt=D("0"),rsub=D("0"),cross=D("0")))
for o in ORDERS:
    if not o["window"]: continue
    a = SKU_CHN[(o["code"],o["chn"])]
    a["cnt"]+=1; a["gm"]+=o["amount"]; a["nr"]+=o["net"]; a["nc"]+=o["net_calc"]
    a["p"]+=o["p"]; a["lv"]+=o["lv"]; a["s"]+=o["s"]; a["f"]+=o["f"]
for o in CROSS:
    SKU_CHN[(o["code"],o["chn"])]["cross"] += o["net_calc"]+o["p"]+o["lv"]
for k in SKU_CHN:
    for key in ("gm","nr","nc","p","lv","s","f","ramt","rsub","cross"): SKU_CHN[k][key]=money(D(SKU_CHN[k][key]))
REF_BY_SKU_CHN = defaultdict(lambda: [D("0"),D("0")])
for r in REFUNDS:
    REF_BY_SKU_CHN[(r["code"],r["chn"])][0]+=r["ramt"]; REF_BY_SKU_CHN[(r["code"],r["chn"])][1]+=r["rsub"]
for k in REF_BY_SKU_CHN: REF_BY_SKU_CHN[k]=[money(x) for x in REF_BY_SKU_CHN[k]]
# 跨期确认拆分（阵地×订单类型）
CROSS_AGG = defaultdict(lambda: dict(cnt=0,nc=D("0"),sub=D("0")))
for o in CROSS:
    a=CROSS_AGG[(o["chn"],o["otype"])]; a["cnt"]+=1; a["nc"]+=o["net_calc"]; a["sub"]+=o["p"]+o["lv"]
for k in CROSS_AGG:
    a=CROSS_AGG[k]; a["nc"]=money(a["nc"]); a["sub"]=money(a["sub"])

wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · {PROMO_NAME}收入专项核验报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"核验窗口起",WINDOW_START,"yyyy-mm-dd"),(5,"核验窗口止",WINDOW_END,"yyyy-mm-dd"),
 (6,"峰值起",PEAK_START,"yyyy-mm-dd"),(7,"峰值止",PEAK_END,"yyyy-mm-dd"),(8,"覆盖阵地数",3,INT),(9,"大促SKU数",18,INT),
 (10,"预售SKU数",6,INT),(11,"预售定金比例",DEPOSIT_RATE,PCT6),(12,"结算批次一止",BATCH1_END,"yyyy-mm-dd"),
 (13,"分摊差异判定界（元）",DIFF_TOL,'0.000'),(14,"报告出具日",REPORT_DATE,"yyyy-mm-dd")]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","数值","口径/说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
# 指标行序（行号供净收入引用）
met=[]
def M(name,fml,exp,fmt,note): met.append((name,fml,exp,fmt,note))
M("订单行总数",f"=COUNTA({OC['A']})",len(ORDERS),INT,"3阵地×18SKU全量订单行")
M("窗口内订单行数",f"=COUNTIFS({OC['T']},1)",len(WIN),INT,"支付日∈[11-01,11-15]")
M("跨期订单行数",f"=COUNTIFS({OC['T']},0)",len(CROSS),INT,"支付日在窗口外")
M("窗口商品金额合计",f"=SUMIFS({OC['K']},{OC['T']},1)",f2(GM_WIN),NUM2,"复算口径分母")
M("窗口账面券后实收合计",f"=SUMIFS({OC['Q']},{OC['T']},1)",f2(NR_REC_WIN),NUM2,"账面值，含分摊差错")
M("窗口复算券后实收合计",f"=SUMIFS({OC['V']},{OC['T']},1)",f2(NR_CAL_WIN),NUM2,"商品金额−四项优惠")
M("优惠分摊差错笔数",f"=COUNTIFS({OC['Y']},1)",len(ERR_FLAG),INT,"账面≠复算（差>0.005元）")
M("优惠分摊差错金额",f"=SUMIFS({OC['X']},{OC['Y']},1)",f2(ERR_ABS),NUM2,"Σ|账面−复算|")
M("分摊差错净差异",f"=SUMIFS({OC['W']},{OC['Y']},1)",f2(ERR_NET),NUM2,"Σ(账面−复算)")
M("平台补贴应结算合计",f"=SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)",f2(SUB_WIN),NUM2,"平台券+直播补贴")
M("平台补贴已结算合计",f"=SUM({SC['F']})",f2(SETTLE_PAID_T),NUM2,"结算台账已结算")
M("补贴未结算金额",f"=SUMIFS({SC['I']},{SC['J']},1)",f2(SETTLE_SHORT),NUM2,"应结算−已结算")
M("补贴未结算批次数",f"=COUNTIFS({SC['J']},1)",N_SETTLE_SHORT,INT,"未结算+部分结算")
M("退款冲减笔数",f"=COUNTA({RC['A']})",len(REFUNDS),INT,"含重复记录")
M("退款冲减金额合计",f"=SUM({RC['E']})",f2(REF_AMT),NUM2,"顾客实退")
M("补贴回补金额合计",f"=SUM({RC['F']})",f2(REF_SUB),NUM2,"平台补贴等比回吐")
M("退款重复冲减笔数",f"=COUNTIFS({RC['J']},1)",len(DUP_RECS),INT,"同单多余记录")
M("退款重复冲减金额",f"=SUMIFS({RC['L']},{RC['J']},1)",f2(DUP_AMT),NUM2,"多余记录退款+回补")
M("峰值漏同步行数",f"=COUNTIFS({OC['U']},1,{OC['S']},\"未同步\")",len(PEAK_UNS),INT,"支付日∈11-10~11-12")
M("峰值漏同步金额",f"=SUMIFS({OC['V']},{OC['U']},1,{OC['S']},\"未同步\")+SUMIFS({OC['L']},{OC['U']},1,{OC['S']},\"未同步\")+SUMIFS({OC['O']},{OC['U']},1,{OC['S']},\"未同步\")",f2(UNSYN_PEAK_AMT),NUM2,"复算实收+平台补贴")
M("未同步总行数",f"=COUNTIFS({OC['S']},\"未同步\")",len(UNSYN_ALL),INT,"含非峰值未同步")
M("非峰值未同步行数",f"=COUNTIFS({OC['U']},0,{OC['S']},\"未同步\")",len(NONPEAK_UNS),INT,"窗口内非峰值日")
M("跨期确认金额",f"=SUMIFS({OC['V']},{OC['T']},0)+SUMIFS({OC['L']},{OC['T']},0)+SUMIFS({OC['O']},{OC['T']},0)",f2(CROSS_AMT),NUM2,"窗口外订单行净额")
# 净收入公式引用上面已写指标单元格
idx={m[0]:17+i for i,m in enumerate(met)}
net_f = f"=B{idx['窗口复算券后实收合计']}+B{idx['平台补贴应结算合计']}-B{idx['退款冲减金额合计']}-B{idx['补贴回补金额合计']}"
M("大促窗口净确认收入",net_f,f2(NET_REVENUE),NUM2,"复算实收+补贴−退款−回补")
idx={m[0]:17+i for i,m in enumerate(met)}  # 含净收入行，供跨表引用
for i,(name,fml,exp,fmt,note) in enumerate(met):
    r=17+i
    put(ws,r,1,name,bold=True); put(ws,r,2,(fml,exp),fmt=fmt); put(ws,r,3,note)
autowidth(ws,[26,20,60]); wrap_all(ws,1)

# 阵地日收入核验（45行=3阵地×15天，窗口内）
ws=wb.create_sheet("阵地日收入核验")
dh=["阵地","支付日期","订单行数","商品金额","平台消费券","店铺券","满减分摊","直播补贴","账面券后实收","复算券后实收","平台补贴合计","未同步行数","未同步金额","峰值日"]
ws.cell(1,1,f"{ENTITY} · 阵地×支付日收入核验（窗口内45行）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
DAY_FMTS={2:"yyyy-mm-dd",3:INT,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:INT,13:NUM2,14:INT}
UNS_AMT_F=lambda r,ds,chn: (f"=SUMIFS({OC['V']},{OC['E']},$A{r},{OC['I']},{ds},{OC['S']},\"未同步\")"
    f"+SUMIFS({OC['L']},{OC['E']},$A{r},{OC['I']},{ds},{OC['S']},\"未同步\")"
    f"+SUMIFS({OC['O']},{OC['E']},$A{r},{OC['I']},{ds},{OC['S']},\"未同步\")")
r=4
for chn in CHANNELS:
    for d in WIN_DATES:
        a=DAY_AGG[(chn,d)]; ds=SERS[d]
        row=[chn,d,
          (f"=COUNTIFS({OC['E']},$A{r},{OC['I']},{ds})",a["cnt"]),
          (f"=SUMIFS({OC['K']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["gm"])),
          (f"=SUMIFS({OC['L']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["p"])),
          (f"=SUMIFS({OC['M']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["s"])),
          (f"=SUMIFS({OC['N']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["f"])),
          (f"=SUMIFS({OC['O']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["lv"])),
          (f"=SUMIFS({OC['Q']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["nr"])),
          (f"=SUMIFS({OC['V']},{OC['E']},$A{r},{OC['I']},{ds})",f2(a["nc"])),
          (f"=E{r}+H{r}",f2(a["p"]+a["lv"])),
          (f"=COUNTIFS({OC['E']},$A{r},{OC['I']},{ds},{OC['S']},\"未同步\")",a["uns"]),
          (UNS_AMT_F(r,ds,chn),f2(a["unsamt"])),
          1 if in_peak(d) else 0]
        for j,v in enumerate(row,1): put(ws,r,j,v,fmt=DAY_FMTS.get(j))
        r+=1
DAY_TOT_R=r  # 49
assert DAY_TOT_R==49
put(ws,DAY_TOT_R,1,"合计",bold=True); put(ws,DAY_TOT_R,2,"—")
D_TOT=lambda k: money(sum((a[k] for a in DAY_AGG.values()),D("0")))
tot_exps=[sum(a["cnt"] for a in DAY_AGG.values()),f2(D_TOT("gm")),f2(D_TOT("p")),f2(D_TOT("s")),f2(D_TOT("f")),
          f2(D_TOT("lv")),f2(D_TOT("nr")),f2(D_TOT("nc")),f2(money(D_TOT("p")+D_TOT("lv"))),
          sum(a["uns"] for a in DAY_AGG.values()),f2(D_TOT("unsamt")),
          sum(1 for c in CHANNELS for d in WIN_DATES if in_peak(d))]
assert tot_exps[0]==len(WIN) and tot_exps[8]==f2(SUB_WIN)
for j in range(3,15):
    col=get_column_letter(j)
    put(ws,DAY_TOT_R,j,(f"=SUM({col}4:{col}48)",tot_exps[j-3]),fmt=DAY_FMTS.get(j),bold=True)
vr=DAY_TOT_R+2
put(ws,vr,1,"勾稽校验",bold=True); ws.merge_cells(start_row=vr,start_column=1,end_row=vr,end_column=6)
for j,h in enumerate(["校验项","复算值","快照值","差异","结果","说明"],1): put(ws,vr+1,j,h,bold=True,fill=HDR)
vchecks=[
 ("阵地日行数合计","=C49",len(WIN),f"=COUNTIFS({OC['T']},1)",len(WIN),INT,False,"45行日核验=窗口内订单行"),
 ("阵地日商品金额合计","=D49",f2(GM_WIN),f"=SUMIFS({OC['K']},{OC['T']},1)",f2(GM_WIN),NUM2,True,"日汇总=订单行汇总"),
 ("阵地日复算实收合计","=J49",f2(NR_CAL_WIN),f"=SUMIFS({OC['V']},{OC['T']},1)",f2(NR_CAL_WIN),NUM2,True,"复算口径一致"),
 ("阵地日平台补贴合计","=K49",f2(SUB_WIN),f"=SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)",f2(SUB_WIN),NUM2,True,"平台券+直播补贴"),
 ("阵地日未同步行数","=L49",len(UNSYN_ALL),f"=COUNTIFS({OC['S']},\"未同步\")",len(UNSYN_ALL),INT,False,"未同步总行数"),
]
for i,(name,lf,lv,rf,rv,fmt,is_money,note) in enumerate(vchecks):
    rr=vr+2+i
    put(ws,rr,1,name); put(ws,rr,2,(lf,lv),fmt=fmt); put(ws,rr,3,(rf,rv),fmt=fmt)
    df=f"=ROUND(B{rr}-C{rr},2)" if is_money else f"=B{rr}-C{rr}"
    put(ws,rr,4,(df,0),fmt=NUM2 if is_money else INT)
    put(ws,rr,5,(f'=IF(ABS(D{rr})<0.005,"通过","失败")',"通过")); put(ws,rr,6,note)
autowidth(ws,[9,12,10,13,12,11,11,11,13,13,12,10,12,9,50]); wrap_all(ws,1); ws.freeze_panes="A4"

# SKU阵地收入核验（54行=18SKU×3阵地，窗口内）
ws=wb.create_sheet("SKU阵地收入核验")
sh=["SKU编码","SKU名称","阵地","订单行数","商品金额","账面券后实收","复算券后实收","平台消费券","直播补贴","店铺券","满减分摊","退款金额","补贴回补","跨期确认金额","窗口净确认收入"]
ws.cell(1,1,f"{ENTITY} · SKU×阵地收入核验（窗口内54格）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
SKU_FMTS={3:INT,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2}
ZERO=[D("0"),D("0")]
r=4
for i,sku in enumerate(SKUS):
    for chn in CHANNELS:
        a=SKU_CHN.get((sku["code"],chn))
        if a is None: a=dict(cnt=0,gm=D("0"),nr=D("0"),nc=D("0"),p=D("0"),lv=D("0"),s=D("0"),f=D("0"),cross=D("0"))
        ra,rb=REF_BY_SKU_CHN.get((sku["code"],chn),ZERO)
        row=[sku["code"],
          (f"=VLOOKUP($A{r},{SKU_RG},2,FALSE)",sku["name"]),chn,
          (f"=COUNTIFS({OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",a["cnt"]),
          (f"=SUMIFS({OC['K']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["gm"])),
          (f"=SUMIFS({OC['Q']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["nr"])),
          (f"=SUMIFS({OC['V']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["nc"])),
          (f"=SUMIFS({OC['L']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["p"])),
          (f"=SUMIFS({OC['O']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["lv"])),
          (f"=SUMIFS({OC['M']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["s"])),
          (f"=SUMIFS({OC['N']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},1)",f2(a["f"])),
          (f"=SUMIFS({RC['E']},{RC['C']},$A{r},{RC['D']},$C{r})",f2(ra)),
          (f"=SUMIFS({RC['F']},{RC['C']},$A{r},{RC['D']},$C{r})",f2(rb)),
          (f"=SUMIFS({OC['V']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},0)"
           f"+SUMIFS({OC['L']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},0)"
           f"+SUMIFS({OC['O']},{OC['B']},$A{r},{OC['E']},$C{r},{OC['T']},0)",f2(a["cross"])),
          (f"=G{r}+H{r}+I{r}-L{r}-M{r}",f2(money(a["nc"]+a["p"]+a["lv"]-ra-rb)))]
        for j,v in enumerate(row,1): put(ws,r,j,v,fmt=SKU_FMTS.get(j))
        r+=1
SKU_TOT_R=r  # 58
assert SKU_TOT_R==58
put(ws,SKU_TOT_R,1,"合计",bold=True); put(ws,SKU_TOT_R,2,"—"); put(ws,SKU_TOT_R,3,"—")
sku_tot=[len(WIN),f2(GM_WIN),f2(NR_REC_WIN),f2(NR_CAL_WIN),f2(PC_WIN),f2(ZB_WIN),f2(SC_WIN),f2(MJ_WIN),
         f2(REF_AMT),f2(REF_SUB),f2(CROSS_AMT),f2(NET_REVENUE)]
for j in range(4,16):
    col=get_column_letter(j); fmt=INT if j==4 else NUM2
    put(ws,SKU_TOT_R,j,(f"=SUM({col}4:{col}57)",sku_tot[j-4]),fmt=fmt,bold=True)
svr=SKU_TOT_R+2
put(ws,svr,1,"勾稽校验",bold=True); ws.merge_cells(start_row=svr,start_column=1,end_row=svr,end_column=6)
for j,h in enumerate(["校验项","复算值","快照值","差异","结果","说明"],1): put(ws,svr+1,j,h,bold=True,fill=HDR)
net_ref=f"='核验结论总览'!B{idx['大促窗口净确认收入']}"
schecks=[
 ("SKU阵地复算实收合计","=G58",f2(NR_CAL_WIN),f"=SUMIFS({OC['V']},{OC['T']},1)",f2(NR_CAL_WIN),NUM2,"54格复算=窗口内合计"),
 ("SKU阵地跨期确认合计","=N58",f2(CROSS_AMT),f"=SUMIFS({OC['V']},{OC['T']},0)+SUMIFS({OC['L']},{OC['T']},0)+SUMIFS({OC['O']},{OC['T']},0)",f2(CROSS_AMT),NUM2,"跨期净额口径一致"),
 ("SKU阵地净确认收入合计","=O58",f2(NET_REVENUE),net_ref,f2(NET_REVENUE),NUM2,"与总览净收入一致"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(schecks):
    rr=svr+2+i
    put(ws,rr,1,name); put(ws,rr,2,(lf,lv),fmt=fmt); put(ws,rr,3,(rf,rv),fmt=fmt)
    put(ws,rr,4,(f"=ROUND(B{rr}-C{rr},2)",0),fmt=NUM2)
    put(ws,rr,5,(f'=IF(ABS(D{rr})<0.005,"通过","失败")',"通过")); put(ws,rr,6,note)
autowidth(ws,[11,32,9,10,12,12,12,11,10,10,11,11,11,13,14,40]); wrap_all(ws,1); ws.freeze_panes="A4"
# ---------- 缺陷核验 ----------
def _uns_amt(u):
    return (f"=SUMIFS({OC['V']},{OC['U']},{u},{OC['S']},\"未同步\")"
            f"+SUMIFS({OC['L']},{OC['U']},{u},{OC['S']},\"未同步\")"
            f"+SUMIFS({OC['O']},{OC['U']},{u},{OC['S']},\"未同步\")")
drows=[
 ["优惠分摊错误","账面券后实收≠商品金额−平台消费券−店铺券−满减分摊−直播补贴（绝对差>0.005元）",
  (f"=COUNTIFS({OC['Y']},1)",len(ERR_FLAG)),(f"=SUMIFS({OC['X']},{OC['Y']},1)",f2(ERR_ABS)),
  (f"=SUMIFS({OC['W']},{OC['Y']},1)",f2(ERR_NET)),"确认差错，需更正","按复算值更正账面券后实收并追溯分摊规则"],
 ["补贴未结算","结算批次台账已结算金额<应结算金额（含未结算、部分结算）",
  (f"=COUNTIFS({SC['J']},1)",N_SETTLE_SHORT),(f"=SUMIFS({SC['I']},{SC['J']},1)",f2(SETTLE_SHORT)),
  "—","确认差错，需催收","核对平台结算单并催收未结算补贴"],
 ["退款重复冲减","同一原订单号出现2笔及以上退款冲减记录（最早一笔为有效）",
  (f"=COUNTIFS({RC['J']},1)",len(DUP_RECS)),(f"=SUMIFS({RC['L']},{RC['J']},1)",f2(DUP_AMT)),
  "—","确认差错，需冲销","冲销多余扣减，按退款单号级核对"],
 ["峰值订单漏同步","支付日期∈[2026-11-10,2026-11-12]且结算同步状态=未同步",
  (f"=COUNTIFS({OC['U']},1,{OC['S']},\"未同步\")",len(PEAK_UNS)),(_uns_amt(1),f2(UNSYN_PEAK_AMT)),
  "—","确认差错，需补同步","补同步财务入账并复核峰值链路"],
 ["非峰值未同步（备查）","窗口内但支付日不在峰值三日且同步状态=未同步",
  (f"=COUNTIFS({OC['U']},0,{OC['S']},\"未同步\")",len(NONPEAK_UNS)),(_uns_amt(0),f2(money(UNSYN_ALL_AMT-UNSYN_PEAK_AMT))),
  "—","备查列示，不计入缺陷","例行同步监控"],
]
sheet_table(wb,"缺陷核验",f"{ENTITY} · {PROMO_NAME}四类收入差错核验",
 ["缺陷类型","判定规则","涉及笔数/批次数","涉及金额（元）","净差异（元）","判定结果","处置建议"],drows,
 [16,58,16,16,14,18,44],{3:INT,4:NUM2,5:NUM2},
 ["差错金额口径：分摊错误=Σ|账面−复算|；未结算=Σ(应结算−已结算)；重复冲减=多余记录退款+回补；漏同步=复算实收+平台补贴。"])

# ---------- 收入勾稽复算 ----------
ws=wb.create_sheet("收入勾稽复算")
ws.cell(1,1,f"{ENTITY} · 收入勾稽复算").font=TF; ws.merge_cells("A1:J1")
put(ws,3,1,"一、结算批次核验（复算应结算=订单行平台补贴按阵地×类型×批次汇总）",bold=True); ws.merge_cells("A3:J3")
for j,h in enumerate(["结算单号","阵地","补贴类型","结算批次","应结算金额","复算应结算金额","勾稽差异","已结算金额","未结算金额","结算状态"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
SET_V0=5
for i,s in enumerate(SETTLEMENTS):
    r=SET_V0+i; sr=SET_D0+i
    col_l="L" if s["typ"]=="平台消费券" else "O"
    row=[(f"='{SN}'!A{sr}",s["sid"]),(f"='{SN}'!B{sr}",s["chn"]),(f"='{SN}'!C{sr}",s["typ"]),(f"='{SN}'!D{sr}",s["batch"]),
         (f"='{SN}'!E{sr}",f2(s["due"])),
         (f"=SUMIFS({OC[col_l]},{OC['E']},'{SN}'!$B${sr},{OC['R']},'{SN}'!$D${sr},{OC['T']},1)",f2(s["due"])),
         (f"=E{r}-F{r}",0.0),(f"='{SN}'!F{sr}",f2(s["paid"])),
         (f"=E{r}-H{r}",f2(s["due"]-s["paid"])),(f"='{SN}'!G{sr}",s["status"])]
    fmts={5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2}
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=fmts.get(j))
SET_V1=SET_V0+len(SETTLEMENTS)-1
put(ws,14,1,"二、退款冲减勾稽",bold=True); ws.merge_cells("A14:J14")
for j,h in enumerate(["核验项","数值","口径说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
REF_IMPACT_T=money(REF_AMT+REF_SUB)
ref_checks=[
 ("退款冲减记录总数",f"=COUNTA({RC['A']})",len(REFUNDS),"含重复冲减记录"),
 ("退款金额合计",f"=SUM({RC['E']})",f2(REF_AMT),"顾客实退"),
 ("补贴回补金额合计",f"=SUM({RC['F']})",f2(REF_SUB),"平台补贴等比回吐"),
 ("退款影响金额合计",f"=SUM({RC['L']})",f2(REF_IMPACT_T),"退款+回补"),
 ("原单存在标记合计",f"=SUM({RC['K']})",len(REFUNDS),"全部原单应存在"),
 ("原单缺失记录数",f"=COUNTA({RC['A']})-SUM({RC['K']})",0,"应为0"),
 ("退款重复冲减笔数",f"=COUNTIFS({RC['J']},1)",len(DUP_RECS),"同单多余记录"),
 ("退款重复冲减金额",f"=SUMIFS({RC['L']},{RC['J']},1)",f2(DUP_AMT),"多余记录影响金额"),
]
r=16
for name,fml,exp,note in ref_checks:
    put(ws,r,1,name,bold=True); put(ws,r,2,(fml,exp),fmt=NUM2 if isinstance(exp,float) else INT); put(ws,r,3,note); r+=1
REF_V1=r-1
put(ws,25,1,"三、跨期确认拆分（阵地×订单类型，支付日在窗口外）",bold=True); ws.merge_cells("A25:J25")
for j,h in enumerate(["阵地","订单类型","跨期行数","复算券后实收","平台补贴","跨期确认金额"],1):
    put(ws,26,j,h,bold=True,fill=HDR)
r=27
for chn in CHANNELS:
    for ot in ORDER_TYPES:
        a=CROSS_AGG.get((chn,ot))
        if a is None: a=dict(cnt=0,nc=D("0"),sub=D("0"))
        row=[chn,ot,
          (f"=COUNTIFS({OC['E']},$A{r},{OC['F']},$B{r},{OC['T']},0)",a["cnt"]),
          (f"=SUMIFS({OC['V']},{OC['E']},$A{r},{OC['F']},$B{r},{OC['T']},0)",f2(a["nc"])),
          (f"=SUMIFS({OC['L']},{OC['E']},$A{r},{OC['F']},$B{r},{OC['T']},0)+SUMIFS({OC['O']},{OC['E']},$A{r},{OC['F']},$B{r},{OC['T']},0)",f2(a["sub"])),
          (f"=D{r}+E{r}",f2(money(a["nc"]+a["sub"])))]
        for j,v in enumerate(row,1): put(ws,r,j,v,fmt={3:INT,4:NUM2,5:NUM2,6:NUM2}.get(j))
        r+=1
CROSS_TOT_R=r  # 36
put(ws,r,1,"合计",bold=True); put(ws,r,2,"—")
tot_c=sum(a["cnt"] for a in CROSS_AGG.values())
tot_nc=money(sum((a["nc"] for a in CROSS_AGG.values()),D("0")))
tot_sub=money(sum((a["sub"] for a in CROSS_AGG.values()),D("0")))
assert tot_c==len(CROSS) and money(tot_nc+tot_sub)==CROSS_AMT
put(ws,r,3,("=SUM(C27:C35)",tot_c),fmt=INT,bold=True)
for j,ev in [(4,f2(tot_nc)),(5,f2(tot_sub)),(6,f2(money(tot_nc+tot_sub)))]:
    put(ws,r,j,(f"=SUM({get_column_letter(j)}27:{get_column_letter(j)}35)",ev),fmt=NUM2,bold=True)
r+=2
put(ws,r,1,"四、总量勾稽（左=底稿复算，右=核验结论总览指标）",bold=True); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
r+=1
for j,h in enumerate(["勾稽项","左值（复算）","右值（总览）","差异","结果","说明"],1): put(ws,r,j,h,bold=True,fill=HDR)
r+=1
checks=[
 ("窗口复算券后实收",f"=SUMIFS({OC['V']},{OC['T']},1)",f2(NR_CAL_WIN),f"='核验结论总览'!B{idx['窗口复算券后实收合计']}",f2(NR_CAL_WIN),"复算口径"),
 ("窗口账面券后实收",f"=SUMIFS({OC['Q']},{OC['T']},1)",f2(NR_REC_WIN),f"='核验结论总览'!B{idx['窗口账面券后实收合计']}",f2(NR_REC_WIN),"账面口径"),
 ("平台补贴应结算",f"=SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)",f2(SUB_WIN),f"='核验结论总览'!B{idx['平台补贴应结算合计']}",f2(SUB_WIN),"平台券+直播补贴"),
 ("结算应结算合计",f"=SUM({SC['E']})",f2(SETTLE_DUE_TOTAL),f"='核验结论总览'!B{idx['平台补贴应结算合计']}",f2(SUB_WIN),"等于订单行补贴"),
 ("退款冲减金额",f"=SUM({RC['E']})",f2(REF_AMT),f"='核验结论总览'!B{idx['退款冲减金额合计']}",f2(REF_AMT),"顾客实退"),
 ("补贴回补金额",f"=SUM({RC['F']})",f2(REF_SUB),f"='核验结论总览'!B{idx['补贴回补金额合计']}",f2(REF_SUB),"平台补贴回吐"),
 ("跨期确认金额",f"=SUMIFS({OC['V']},{OC['T']},0)+SUMIFS({OC['L']},{OC['T']},0)+SUMIFS({OC['O']},{OC['T']},0)",f2(CROSS_AMT),f"='核验结论总览'!B{idx['跨期确认金额']}",f2(CROSS_AMT),"窗口外净额"),
 ("大促窗口净确认收入",f"=SUMIFS({OC['V']},{OC['T']},1)+SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)-SUM({RC['E']})-SUM({RC['F']})",f2(NET_REVENUE),f"='核验结论总览'!B{idx['大促窗口净确认收入']}",f2(NET_REVENUE),"复算实收+补贴−退款−回补"),
 ("优惠分摊差错金额",f"=SUMIFS({OC['X']},{OC['Y']},1)",f2(ERR_ABS),f"='核验结论总览'!B{idx['优惠分摊差错金额']}",f2(ERR_ABS),"Σ|差异|"),
 ("补贴未结算金额",f"=SUMIFS({SC['I']},{SC['J']},1)",f2(SETTLE_SHORT),f"='核验结论总览'!B{idx['补贴未结算金额']}",f2(SETTLE_SHORT),"应结−已结"),
 ("退款重复冲减金额",f"=SUMIFS({RC['L']},{RC['J']},1)",f2(DUP_AMT),f"='核验结论总览'!B{idx['退款重复冲减金额']}",f2(DUP_AMT),"多余记录影响"),
]
for name,lf,lv,rf,rv,note in checks:
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0),fmt=NUM2)
    put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
    r+=1
CHK_LAST=r-1
autowidth(ws,[30,10,14,12,13,13,13,13,13,10,16,12,13,14,14,14,46]); wrap_all(ws,1); ws.freeze_panes="A3"

# ---------- 底稿快照 ----------
ws=wb.create_sheet(SN)
ws.cell(1,1,f"{ENTITY} · {PROMO_NAME}核验底稿快照").font=TF; ws.merge_cells("A1:Y1")
ws.cell(3,1,"底稿=源数据镜像+复算辅助列：订单段T窗口内标记/U峰值日标记/V复算券后实收/W券后实收差异/X差异绝对值/Y分摊异常标记；退款段I序号/J重复冲减标记/K原单存在标记/L影响金额；结算段I未结算差额/J未结算标记。").font=NF
ws.merge_cells("A3:Y3")
put(ws,SKU_T,1,"SKU主数据（18个大促SKU）",bold=True); ws.merge_cells(start_row=SKU_T,start_column=1,end_row=SKU_T,end_column=6)
for j,h in enumerate(["SKU编码","SKU名称","品类","大促价（元）","是否预售","预售定金单价（元）"],1):
    put(ws,SKU_H,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS):
    rr=SKU_D0+i
    put(ws,rr,1,s["code"]); put(ws,rr,2,s["name"]); put(ws,rr,3,s["cat"])
    put(ws,rr,4,f2(s["promo"]),fmt=NUM2); put(ws,rr,5,"是" if s["presale"] else "否")
    put(ws,rr,6,f2(s["deposit"]) if s["deposit"] else "—",fmt=NUM2 if s["deposit"] else None)
put(ws,ORD_T_,1,f"订单行流水底稿（{N_O}行，A-S为源数据，T-Y为复算辅助列）",bold=True); ws.merge_cells(start_row=ORD_T_,start_column=1,end_row=ORD_T_,end_column=25)
ORD_HDRS=["订单号","SKU编码","SKU名称","品类","阵地","订单类型","预售组号","下单日期","支付日期","数量",
          "商品金额","平台消费券","店铺券","满减分摊","直播补贴","直播来源","券后实收金额","结算批次","结算同步状态",
          "窗口内标记","峰值日标记","复算券后实收","券后实收差异","差异绝对值","分摊异常标记"]
for j,h in enumerate(ORD_HDRS,1): put(ws,ORD_H,j,h,bold=True,fill=HDR)
SN_FMTS={8:"yyyy-mm-dd",9:"yyyy-mm-dd",10:INT,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,17:NUM2,20:INT,21:INT,22:NUM2,23:NUM2,24:NUM2,25:INT}
for i,o in enumerate(ORDERS):
    rr=ORD_D0+i
    lit=[o["oid"],o["code"],o["sname"],o["cat"],o["chn"],o["otype"],o["grp"],o["od"],o["pay"],o["qty"],
         f2(o["amount"]),f2(o["p"]),f2(o["s"]),f2(o["f"]),f2(o["lv"]),o["live"],f2(o["net"]),o["batch"],o["sync"]]
    for j,v in enumerate(lit,1): put(ws,rr,j,v,fmt=SN_FMTS.get(j))
    t_exp=1 if o["window"] else 0; u_exp=1 if o["peak"] else 0
    nf=(f"=IF(ABS(W{rr})>{DIFF_TOL},1,0)")
    put(ws,rr,20,(f"=IF(AND(I{rr}>={int(ser(WINDOW_START))},I{rr}<={int(ser(WINDOW_END))}),1,0)",t_exp),fmt=INT)
    put(ws,rr,21,(f"=IF(AND(I{rr}>={int(ser(PEAK_START))},I{rr}<={int(ser(PEAK_END))}),1,0)",u_exp),fmt=INT)
    put(ws,rr,22,(f"=K{rr}-L{rr}-M{rr}-N{rr}-O{rr}",f2(o["net_calc"])),fmt=NUM2)
    put(ws,rr,23,(f"=Q{rr}-V{rr}",f2(o["net"]-o["net_calc"])),fmt=NUM2)
    put(ws,rr,24,(f"=ABS(W{rr})",f2(abs(o["net"]-o["net_calc"]))),fmt=NUM2)
    y_exp=1 if abs(o["net"]-o["net_calc"])>DIFF_TOL else 0
    put(ws,rr,25,(nf,y_exp),fmt=INT)
put(ws,REF_T_,1,f"退款冲减记录底稿（{M_R}行，A-H为源数据，I-L为复算辅助列）",bold=True); ws.merge_cells(start_row=REF_T_,start_column=1,end_row=REF_T_,end_column=12)
REF_HDRS=["退款单号","原订单号","SKU编码","阵地","退款金额","补贴回补金额","退款日期","退款状态","序号","重复冲减标记","原单存在标记","影响金额"]
for j,h in enumerate(REF_HDRS,1): put(ws,REF_H,j,h,bold=True,fill=HDR)
for i,r0 in enumerate(REFUNDS):
    rr=REF_D0+i
    put(ws,rr,1,r0["rid"]); put(ws,rr,2,r0["oid"]); put(ws,rr,3,r0["code"]); put(ws,rr,4,r0["chn"])
    put(ws,rr,5,f2(r0["ramt"]),fmt=NUM2); put(ws,rr,6,f2(r0["rsub"]),fmt=NUM2)
    put(ws,rr,7,r0["rdate"],fmt="yyyy-mm-dd"); put(ws,rr,8,r0["status"])
    put(ws,rr,9,(f"=COUNTIF($B${REF_D0}:B{rr},B{rr})",r0["seq"]),fmt=INT)
    put(ws,rr,10,(f"=IF(I{rr}>1,1,0)",r0["dup"]),fmt=INT)
    put(ws,rr,11,(f"=IF(COUNTIF({OC['A']},B{rr})>0,1,0)",1),fmt=INT)
    put(ws,rr,12,(f"=E{rr}+F{rr}",f2(r0["ramt"]+r0["rsub"])),fmt=NUM2)
put(ws,SET_T_,1,f"结算批次台账底稿（{len(SETTLEMENTS)}行，A-H为源数据，I-J为复算辅助列）",bold=True); ws.merge_cells(start_row=SET_T_,start_column=1,end_row=SET_T_,end_column=10)
SET_HDRS=["结算单号","阵地","补贴类型","结算批次","应结算金额","已结算金额","结算状态","结算日期","未结算差额","未结算标记"]
for j,h in enumerate(SET_HDRS,1): put(ws,SET_H,j,h,bold=True,fill=HDR)
for i,s in enumerate(SETTLEMENTS):
    rr=SET_D0+i
    put(ws,rr,1,s["sid"]); put(ws,rr,2,s["chn"]); put(ws,rr,3,s["typ"]); put(ws,rr,4,s["batch"])
    put(ws,rr,5,f2(s["due"]),fmt=NUM2); put(ws,rr,6,f2(s["paid"]),fmt=NUM2); put(ws,rr,7,s["status"])
    put(ws,rr,8,s["sdate"],fmt="yyyy-mm-dd")
    put(ws,rr,9,(f"=E{rr}-F{rr}",f2(s["due"]-s["paid"])),fmt=NUM2)
    put(ws,rr,10,(f"=IF(I{rr}>0.005,1,0)",1 if s["due"]-s["paid"]>DIFF_TOL else 0),fmt=INT)
autowidth(ws,[16,11,32,10,9,11,11,12,12,7,12,12,10,11,11,9,14,9,11,10,10,12,11,11,10,
              18,16,11,9,12,14,12,10,8,10,12,13,11,14])
wrap_all(ws,1)

# ---------- 统计与核验 ----------
ws=wb.create_sheet("统计与核验")
DEP_N=sum(1 for o in ORDERS if o["otype"]=="预售定金"); BAL_N=sum(1 for o in ORDERS if o["otype"]=="预售尾款")
SPT_N=sum(1 for o in ORDERS if o["otype"]=="现货")
stats_rows=[
 ("订单行总数",f"=COUNTA({OC['A']})",len(ORDERS),"3阵地×18SKU全量"),
 ("窗口内订单行数",f"=COUNTIFS({OC['T']},1)",len(WIN),"支付日∈[11-01,11-15]"),
 ("跨期订单行数",f"=COUNTIFS({OC['T']},0)",len(CROSS),"支付日在窗口外"),
 ("现货行数",f"=COUNTIFS({OC['F']},\"现货\")",SPT_N,"订单类型=现货"),
 ("预售定金行数",f"=COUNTIFS({OC['F']},\"预售定金\")",DEP_N,"订单类型=预售定金"),
 ("预售尾款行数",f"=COUNTIFS({OC['F']},\"预售尾款\")",BAL_N,"订单类型=预售尾款"),
 ("预售配对差异",f"=ABS(COUNTIFS({OC['F']},\"预售定金\")-COUNTIFS({OC['F']},\"预售尾款\"))",0,"定金=尾款行数"),
 ("阵地日核验行数",f"=COUNTA('阵地日收入核验'!$A$4:$A$48)",45,"3阵地×15天"),
 ("SKU阵地核验行数",f"=COUNTA('SKU阵地收入核验'!$A$4:$A$57)",54,"18SKU×3阵地"),
 ("结算批次核验行数",f"=COUNTA('收入勾稽复算'!$A${SET_V0}:$A${SET_V1})",len(SETTLEMENTS),"8条有效记录"),
 ("退款冲减记录数",f"=COUNTA({RC['A']})",len(REFUNDS),"含重复记录"),
 ("结算应结算合计",f"=SUM({SC['E']})",f2(SETTLE_DUE_TOTAL),"平台补贴应结算"),
 ("订单行平台补贴合计",f"=SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)",f2(SUB_WIN),"平台券+直播补贴"),
 ("应结算−订单补贴勾稽差",f"=ROUND(SUM({SC['E']})-(SUMIFS({OC['L']},{OC['T']},1)+SUMIFS({OC['O']},{OC['T']},1)),2)",0.0,"差=0"),
 ("分摊差错笔数",f"=COUNTIFS({OC['Y']},1)",len(ERR_FLAG),"账面≠复算"),
 ("补贴未结算批次数",f"=COUNTIFS({SC['J']},1)",N_SETTLE_SHORT,"未结算+部分结算"),
 ("退款重复冲减笔数",f"=COUNTIFS({RC['J']},1)",len(DUP_RECS),"同单多余记录"),
 ("峰值漏同步行数",f"=COUNTIFS({OC['U']},1,{OC['S']},\"未同步\")",len(PEAK_UNS),"支付日∈峰值三日"),
 ("未同步总行数",f"=COUNTIFS({OC['S']},\"未同步\")",len(UNSYN_ALL),"含非峰值"),
 ("窗口商品金额合计",f"=SUMIFS({OC['K']},{OC['T']},1)",f2(GM_WIN),"复算口径分母"),
 ("窗口复算券后实收合计",f"=SUMIFS({OC['V']},{OC['T']},1)",f2(NR_CAL_WIN),"商品金额−四项优惠"),
 ("大促窗口净确认收入",f"='核验结论总览'!B{idx['大促窗口净确认收入']}",f2(NET_REVENUE),"复算实收+补贴−退款−回补"),
]
# 表结构：项目/核验值(公式)/期望值/差异/结果/说明
ws.cell(1,1,f"{ENTITY} · {PROMO_NAME}统计闭合核验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["统计项目","核验值","期望值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,(name,fml,exp,note) in enumerate(stats_rows):
    rr=4+i
    put(ws,rr,1,name,bold=True); put(ws,rr,2,(fml,exp))
    put(ws,rr,3,exp,fmt=INT if isinstance(exp,int) else NUM2)
    is_cnt = isinstance(exp,int)
    put(ws,rr,4,(f"=B{rr}-C{rr}" if is_cnt else f"=ROUND(B{rr}-C{rr},2)",0),fmt=INT if is_cnt else NUM2)
    put(ws,rr,5,(f'=IF(ABS(D{rr})<0.005,"通过","失败")',"通过")); put(ws,rr,6,note)
CLO_R=4+len(stats_rows)
put(ws,CLO_R,1,"统计闭合结论",bold=True)
put(ws,CLO_R,2,(f'=IF(COUNTIF(E4:E{CLO_R-1},"失败")=0,"全部闭合","存在差异")',"全部闭合"))
put(ws,CLO_R,3,"—"); put(ws,CLO_R,4,"—"); put(ws,CLO_R,5,"—")
put(ws,CLO_R,6,"E列全部通过即统计闭合")
autowidth(ws,[26,16,14,10,10,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 语义复算 + 落盘 ----------
max_err=validate_formula_semantics(wb)
del_path=os.path.join(DEL,"大促收入核验报告.xlsx")
save_cached(wb,del_path)
print("deliverable saved:",del_path,"sheets:",wb.sheetnames,"max_err=",max_err)

# ---------- stats.json ----------
CHN_AGG={}
for chn in CHANNELS:
    rows=[o for o in WIN if o["chn"]==chn]
    CHN_AGG[chn]=dict(orders=len(rows),gm=f2(sum((o["amount"] for o in rows),D("0"))),
        nr_calc=f2(sum((o["net_calc"] for o in rows),D("0"))),subsidy=f2(sum((o["p"]+o["lv"] for o in rows),D("0"))))
PK_AGG={}
for tag,rows in (("peak",[o for o in WIN if o["peak"]]),("nonpeak",[o for o in WIN if not o["peak"]])):
    PK_AGG[tag]=dict(orders=len(rows),gm=f2(sum((o["amount"] for o in rows),D("0"))),
        nr_calc=f2(sum((o["net_calc"] for o in rows),D("0"))))
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"promo":PROMO_NAME,
 "window":{"start":WINDOW_START.isoformat(),"end":WINDOW_END.isoformat(),
           "peak":[PEAK_START.isoformat(),PEAK_END.isoformat()],"batch1_end":BATCH1_END.isoformat(),
           "report_date":REPORT_DATE.isoformat()},
 "counts":{"orders":len(ORDERS),"window":len(WIN),"cross":len(CROSS),
   "spot":SPT_N,"deposit":DEP_N,"balance":BAL_N,
   "refunds":len(REFUNDS),"refund_valid":len(REFUNDS)-len(DUP_RECS),"refund_dup":len(DUP_RECS),
   "settlements":len(SETTLEMENTS),"settle_short":N_SETTLE_SHORT,
   "err_lines":len(ERR_FLAG),"unsynced":len(UNSYN_ALL),"peak_unsynced":len(PEAK_UNS),"nonpeak_unsynced":len(NONPEAK_UNS)},
 "amounts":{"gm_win":f2(GM_WIN),"nr_recorded_win":f2(NR_REC_WIN),"nr_calc_win":f2(NR_CAL_WIN),
   "platform_coupon":f2(PC_WIN),"store_coupon":f2(SC_WIN),"full_reduce":f2(MJ_WIN),"live_subsidy":f2(ZB_WIN),
   "platform_subsidy":f2(SUB_WIN),"refund_amt":f2(REF_AMT),"clawback":f2(REF_SUB),
   "net_revenue":f2(NET_REVENUE),"cross_amount":f2(CROSS_AMT),
   "settle_due":f2(SETTLE_DUE_TOTAL),"settle_paid":f2(SETTLE_PAID_T),"settle_short":f2(SETTLE_SHORT),
   "err_abs":f2(ERR_ABS),"err_net":f2(ERR_NET),"dup_impact":f2(DUP_AMT),
   "unsynced_peak_amt":f2(UNSYN_PEAK_AMT),"unsynced_all_amt":f2(UNSYN_ALL_AMT)},
 "by_channel":CHN_AGG,"by_period":PK_AGG,
 "defect_details":{
   "err_oids":[o["oid"] for o in ERR_FLAG],
   "dup_oids":[r["oid"] for r in DUP_RECS],
   "settle_short_sids":[s["sid"] for s in SETTLEMENTS if s["due"]-s["paid"]>DIFF_TOL],
   "peak_unsynced_oids":[o["oid"] for o in PEAK_UNS]},
 "deliverable":{"file":"大促收入核验报告.xlsx","sheets":wb.sheetnames,
   "formula_cells":sum(1 for wsx in wb for row in wsx for c in row if c.data_type=='f'),
   "max_semantic_error":max_err},
 "attachments":["附件01_大促收入核验任务书与口径规则.xlsx","附件02_大促商品阵地与优惠规则台账.xlsx",
   "附件03_大促订单行流水.xlsx","附件04_平台结算与退款回补台账.xlsx","附件05_缺陷核验规则矩阵.xlsx"],
 "closures":{"orders_total_eq":len(ORDERS)==len(WIN)+len(CROSS),
   "settle_due_eq_subsidy":SETTLE_DUE_TOTAL==ORDER_SUBSIDY_WIN,
   "net_recon":money(NR_CAL_WIN+SUB_WIN-REF_AMT-REF_SUB)==NET_REVENUE,
   "cal_recon":money(GM_WIN-PC_WIN-SC_WIN-MJ_WIN-ZB_WIN-NR_CAL_WIN)==0,
   "book_vs_calc_eq_errnet":money(NR_REC_WIN-NR_CAL_WIN)==ERR_NET},
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fp:
    json.dump(stats,fp,ensure_ascii=False,indent=2)
print("stats.json saved")
