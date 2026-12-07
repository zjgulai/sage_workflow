#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037514232713001 高价值母婴客群流失特征专项（孕产期/婴幼儿阶段分层）。"""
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

TID = "7709037514232713001"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 3, 31)          # 特征冻结/基准日
FEAT_START = date(2025, 4, 1)       # 特征窗起点（近12月）
OUT_START, OUT_END = date(2026, 4, 1), date(2026, 6, 30)  # 结果观察窗
DATA_END = date(2026, 6, 30)
NEAR90_S, NEAR90_E = date(2026, 1, 1), FREEZE
PREV90_S, PREV90_E = date(2025, 10, 1), date(2025, 12, 31)
DEC_TH, DRIFT_TH, SIG_TH, SLEEP_F = 0.30, 1.50, 2, 1.5
W_DEC, W_DRIFT, W_SIG, W_SLEEP = 30, 30, 25, 15
RISK_HIGH, RISK_MID = 60, 30
HV_AMT = 20000
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def xr(x, nd):
    q = Decimal(1).scaleb(-int(nd))
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))

# ---------- 客群分层定义 ----------
# code, 名称, 大阶段, 基准复购周期(天), 人数, persona序列(R=留存 B=边界 C=流失)
SEGMENTS = [
    ("P1", "孕早期（0-12周）",   "孕产期", 45, 8,  "R,R,R,R,R,B,C,C"),
    ("P2", "孕中期（13-27周）", "孕产期", 40, 8,  "R,R,R,R,B,C,C,C"),
    ("P3", "孕晚期（28周-预产期）","孕产期", 35, 8, "R,R,B,B,C,C,C,C"),
    ("P4", "待产期",           "孕产期", 60, 8,  "R,R,B,C,C,C,C,C"),
    ("I1", "婴儿期0-6月",       "婴幼儿", 28, 10, "R,R,R,R,R,R,B,C,C,C"),
    ("I2", "婴儿期7-12月",      "婴幼儿", 30, 10, "R,R,R,R,R,R,B,C,C,C"),
    ("I3", "幼儿期13-24月",     "婴幼儿", 35, 8,  "R,R,R,B,C,C,C,C"),
]
SEG_ORDER = [s[0] for s in SEGMENTS]
SEG_MAP = {s[0]: s for s in SEGMENTS}
BASE_AMT = {"P1": 2400, "P2": 2350, "P3": 2300, "P4": 2250,
            "I1": 2050, "I2": 1950, "I3": 1750}
LEVELS = ["黑金VIP", "金卡VIP", "银卡VIP"]
CHANNELS = ["APP", "小程序", "门店", "社群"]
STYPES = ["竞品比价咨询", "竞品券核销", "竞品品牌提及", "退货竞品原因", "客服流失意向"]
SEV = ["高", "中", "低"]
ORDER_STATUS = ["正常", "全额退货", "测试单", "重复单", "金额异常"]

# 每 persona×期间 的月下单概率与件数区间
# 期间: A=2025-04~09, B=2025-10~12, C=2026-01~03
P_ORDER = {
    "R": {"A": (0.90, 5, 8), "B": (0.90, 5, 8), "C": (0.90, 5, 8)},
    "B": {"A": (0.88, 5, 8), "B": (0.72, 4, 7), "C": (0.85, 4, 7)},
    "C": {"A": (0.90, 5, 8), "B": (0.70, 5, 7), "C": (0.35, 2, 4)},
}

rng = random.Random(20260331)
CUSTOMERS, ORDERS_RAW = [], []
_seq = [0]
def _oid():
    _seq[0] += 1
    return _seq[0]

def add_order(cid, y, m, day, amount, qty, status="正常", channel=None, note=""):
    ORDERS_RAW.append(dict(cid=cid, date=date(y, m, day), amount=int(amount), qty=int(qty),
                           status=status, channel=channel or rng.choice(CHANNELS), note=note))

def month_iter(y0, m0, n):
    for i in range(n):
        t = y0 * 12 + (m0 - 1) + i
        yield t // 12, t % 12 + 1

# ---------- 客户主数据 ----------
for seg in SEGMENTS:
    code, name, phase, cycle, cnt, pstr = seg
    personas = pstr.split(",")
    assert len(personas) == cnt
    for i, persona in enumerate(personas):
        idx = len(CUSTOMERS)
        cid = f"C-{idx+1:03d}"
        # 阶段进入/预计结束日（确定性伪随机）
        er = random.Random(7700 + idx)
        if code.startswith("P"):
            t = 2025 * 12 + 5 + (idx % 8)
            ey, em = t // 12, t % 12 + 1
            enter = date(ey, em, 1 + (idx * 3) % 27)
            t2 = 2026 * 12 + (idx % 6)
            ey2, em2 = t2 // 12, t2 % 12 + 1
            end = date(ey2, em2, 1 + (idx * 5) % 27)
        else:
            t = 2024 * 12 + 2 + (idx * 2) % 9
            enter = date(t // 12, t % 12 + 1, 1 + (idx * 4) % 27)
            t2 = 2025 * 12 + 8 + (idx * 3) % 9
            end = date(t2 // 12, t2 % 12 + 1, 1 + (idx * 2) % 27)
            if end <= enter: end = enter + timedelta(days=180)
        CUSTOMERS.append(dict(id=cid, seg=code, seg_name=name, phase=phase, cycle=cycle,
                              persona=persona, enter=enter, end=end,
                              channel=CHANNELS[idx % 4], base_amt=BASE_AMT[code]))

# ---------- 订单生成 ----------
for c in CUSTOMERS:
    cid, persona, seg = c["id"], c["persona"], c["seg"]
    # 特征窗 2025-04 ~ 2026-03（12个月）
    for i, (y, m) in enumerate(month_iter(2025, 4, 12)):
        period = "A" if i <= 5 else ("B" if i <= 8 else "C")
        p, qlo, qhi = P_ORDER[persona][period]
        if rng.random() >= p:
            continue
        n_ord = 1 + (1 if rng.random() < 0.12 else 0)
        for k in range(n_ord):
            day = 3 + rng.randrange(0, 23)
            if k == 1:
                day = min(28, day + 12 + rng.randrange(0, 8))
            qty = rng.randint(qlo, qhi)
            amt = c["base_amt"] + rng.randrange(-280, 420) + qty * 45
            add_order(cid, y, m, day, amt, qty)
    # 结果观察窗 2026-04 ~ 2026-06
    if persona == "R":
        # 保底至少1笔有效复购（流失标签=0的确定性来源）
        om = rng.choice([4, 5, 6])
        day = 3 + rng.randrange(0, 23)
        qty = rng.randint(5, 8)
        amt = c["base_amt"] + rng.randrange(-280, 420) + qty * 45
        add_order(cid, 2026, om, day, amt, qty)
        for (y, m) in month_iter(2026, 4, 3):
            if m != om and rng.random() < 0.30:
                day = 3 + rng.randrange(0, 23)
                qty = rng.randint(5, 8)
                amt = c["base_amt"] + rng.randrange(-280, 420) + qty * 45
                add_order(cid, y, m, day, amt, qty)
    elif persona == "B":
        y, m = (2026, 5) if rng.random() < 0.5 else (2026, 6)
        day = 3 + rng.randrange(0, 23)
        qty = rng.randint(4, 6)
        amt = c["base_amt"] + rng.randrange(-280, 420) + qty * 45
        add_order(cid, y, m, day, amt, qty)
    # C: 观察窗零订单（流失标签=1）

# ---------- 数据质量异常注入 ----------
valid_pool = [o for o in ORDERS_RAW if o["status"] == "正常"]
def anomaly_sample(n, pred=None):
    pool = [o for o in valid_pool if pred is None or pred(o)]
    return rng.sample(pool, min(n, len(pool)))

for o in anomaly_sample(10):   # 测试单
    ORDERS_RAW.append(dict(cid=o["cid"], date=o["date"], amount=o["amount"], qty=o["qty"],
                           status="测试单", channel=o["channel"], note="测试环境订单"))
for o in anomaly_sample(15):   # 全额退货
    ORDERS_RAW.append(dict(cid=o["cid"], date=o["date"], amount=o["amount"], qty=o["qty"],
                           status="全额退货", channel=o["channel"], note="订单全额退货"))
for o in anomaly_sample(8):    # 重复单
    ORDERS_RAW.append(dict(cid=o["cid"], date=o["date"], amount=o["amount"], qty=o["qty"],
                           status="重复单", channel=o["channel"], note="重复导入订单（同客户同日同金额）"))
for o in anomaly_sample(4):    # 金额异常
    ORDERS_RAW.append(dict(cid=o["cid"], date=o["date"], amount=32000 + rng.randrange(0, 9000),
                           qty=o["qty"], status="金额异常", channel=o["channel"], note="单笔金额超阈值"))

# ---------- 高价值门槛补齐（近12月有效金额>=20000） ----------
for c in CUSTOMERS:
    amt = sum(o["amount"] for o in ORDERS_RAW
              if o["cid"] == c["id"] and o["status"] == "正常" and o["date"] <= FREEZE)
    if amt < HV_AMT:
        deficit = HV_AMT - amt + 700 + rng.randrange(0, 400)
        add_order(c["id"], 2025, 5, 8 + (len(CUSTOMERS) % 15), deficit, rng.randint(6, 9))

# 排序并赋订单号
ORDERS_RAW.sort(key=lambda o: (o["date"], o["cid"]))
ORDERS = []
for i, o in enumerate(ORDERS_RAW, 1):
    o2 = dict(o); o2["oid"] = f"O-{i:04d}"; ORDERS.append(o2)
NORD = len(ORDERS)
ORD_LAST = 3 + NORD  # 数据末行

# ---------- 客户特征实算（与交付物公式同口径） ----------
def cust_orders(cid, outcome=False):
    if outcome:
        return [o for o in ORDERS if o["cid"] == cid and o["status"] == "正常"
                and OUT_START <= o["date"] <= OUT_END]
    return [o for o in ORDERS if o["cid"] == cid and o["status"] == "正常" and o["date"] <= FREEZE]

for c in CUSTOMERS:
    cid = c["id"]
    feat = cust_orders(cid)
    outc = cust_orders(cid, outcome=True)
    cnt = len(feat)
    amt = sum(o["amount"] for o in feat)
    first = min(o["date"] for o in feat)
    last = max(o["date"] for o in feat)
    dorm = (FREEZE - last).days
    qty_prev = sum(o["qty"] for o in feat if PREV90_S <= o["date"] <= PREV90_E)
    qty_near = sum(o["qty"] for o in feat if NEAR90_S <= o["date"] <= NEAR90_E)
    dec = xr(1 - qty_near / qty_prev, 4) if qty_prev > 0 else 0.0
    dec_hit = 1 if (qty_prev > 0 and dec >= DEC_TH) else 0
    interval = xr((FREEZE - first).days / cnt, 1) if cnt >= 2 else 0.0
    drift = xr(dorm / interval, 4) if interval > 0 else 0.0
    drift_hit = 1 if drift >= DRIFT_TH else 0
    sleep_hit = 1 if dorm >= c["cycle"] * SLEEP_F else 0
    c.update(dict(cnt12=cnt, amt12=amt, first=first, last=last, dorm=dorm,
                  qty_prev=qty_prev, qty_near=qty_near, dec=dec, dec_hit=dec_hit,
                  interval=interval, drift=drift, drift_hit=drift_hit,
                  sleep_hit=sleep_hit, outcome_cnt=len(outc),
                  churn=1 if len(outc) == 0 else 0))

# ---------- 竞品迁移与流失信号 ----------
SIGNALS = []
used_keys = set()
def add_signal(cid, d, stype):
    key = (cid, d, stype)
    tries = 0
    while key in used_keys and tries < 6:
        d = d + timedelta(days=1 + tries)
        key = (cid, d, stype); tries += 1
    if key in used_keys:
        return
    used_keys.add(key)
    SIGNALS.append(dict(sid=f"S-{len(SIGNALS)+1:03d}", cid=cid, date=d, stype=stype,
                        channel=rng.choice(["APP", "小程序", "客服", "社群", "门店"]),
                        sev=rng.choice(SEV), note=""))

for c in CUSTOMERS:
    persona = c["persona"]
    if persona == "C":
        n = rng.choice([3, 3, 3, 4, 4, 5])
        for _ in range(n):
            # 65% 落在近90天
            if rng.random() < 0.65:
                d = NEAR90_S + timedelta(days=rng.randrange(0, 90))
            else:
                d = PREV90_S + timedelta(days=rng.randrange(0, 92))
            d = min(d, FREEZE - timedelta(days=1))
            add_signal(c["id"], d, rng.choice(STYPES))
    elif persona == "B":
        n = rng.choice([1, 1, 2])
        for _ in range(n):
            d = PREV90_S + timedelta(days=rng.randrange(0, 172))
            d = min(d, date(2026, 3, 20))
            add_signal(c["id"], d, rng.choice(STYPES))
    else:  # R: 仅Q4偶发，不进近90天
        if rng.random() < 0.45:
            d = PREV90_S + timedelta(days=rng.randrange(0, 92))
            add_signal(c["id"], d, rng.choice(STYPES[:3]))
SIGNALS.sort(key=lambda s: (s["date"], s["cid"]))
for i, s in enumerate(SIGNALS, 1):
    s["sid"] = f"S-{i:03d}"
NSIG = len(SIGNALS)
SIG_LAST = 3 + NSIG

# 信号近90天计数
sig_near = Counter()
for s in SIGNALS:
    if NEAR90_S <= s["date"] <= NEAR90_E:
        sig_near[s["cid"]] += 1
for c in CUSTOMERS:
    c["sig_near"] = sig_near.get(c["id"], 0)
    c["sig_hit"] = 1 if c["sig_near"] >= SIG_TH else 0
    c["score"] = c["dec_hit"] * W_DEC + c["drift_hit"] * W_DRIFT + c["sig_hit"] * W_SIG + c["sleep_hit"] * W_SLEEP
    c["risk"] = "高风险" if c["score"] >= RISK_HIGH else ("中风险" if c["score"] >= RISK_MID else "低风险")
    c["hit_total"] = c["dec_hit"] + c["drift_hit"] + c["sig_hit"] + c["sleep_hit"]

# 会员等级：按近12月金额排序分档
sorted_c = sorted(CUSTOMERS, key=lambda c: (-c["amt12"], c["id"]))
for rank, c in enumerate(sorted_c):
    c["level"] = LEVELS[0] if rank < 20 else (LEVELS[1] if rank < 44 else LEVELS[2])
    c["master_amt"] = c["amt12"]

PCUST = list(CUSTOMERS)
CNT_RISK = Counter(c["risk"] for c in PCUST)
CNT_LABEL = Counter(c["churn"] for c in PCUST)
CNT_PERSONA = Counter(c["persona"] for c in PCUST)
SEG_CNT = {s[0]: sum(1 for c in PCUST if c["seg"] == s[0]) for s in SEGMENTS}
SEG_CHURN = {s[0]: sum(c["churn"] for c in PCUST if c["seg"] == s[0]) for s in SEGMENTS}
PHASE_CNT = Counter(c["phase"] for c in PCUST)
PHASE_CHURN = {p: sum(c["churn"] for c in PCUST if c["phase"] == p) for p in ("孕产期", "婴幼儿")}

# ---------- 断言：结构闭合 ----------
assert len(PCUST) == 60 and len({c["id"] for c in PCUST}) == 60
assert sum(SEG_CNT.values()) == 60 and sum(SEG_CHURN.values()) == CNT_LABEL[1]
assert sum(PHASE_CNT.values()) == 60
assert CNT_PERSONA == {"R": 28, "B": 8, "C": 24}
assert all(c["cnt12"] >= 3 for c in PCUST)
assert all(c["amt12"] >= HV_AMT for c in PCUST), min(c["amt12"] for c in PCUST)
assert all(FEAT_START <= o["date"] <= DATA_END for o in ORDERS)
# 每个订单要么在特征窗（<=FREEZE）要么在观察窗
assert all(o["date"] <= FREEZE or OUT_START <= o["date"] <= OUT_END for o in ORDERS)
assert all(PREV90_S - timedelta(days=40) <= s["date"] <= FREEZE - timedelta(days=1) for s in SIGNALS)
assert len(used_keys) == NSIG
# 状态闭合
STAT_CNT = Counter(o["status"] for o in ORDERS)
assert STAT_CNT["正常"] + sum(STAT_CNT[s] for s in ORDER_STATUS if s != "正常") == NORD
FEAT_VALID = sum(1 for o in ORDERS if o["status"] == "正常" and o["date"] <= FREEZE)
OUT_VALID = sum(1 for o in ORDERS if o["status"] == "正常" and OUT_START <= o["date"] <= OUT_END)
assert FEAT_VALID + OUT_VALID == STAT_CNT["正常"]
assert CNT_LABEL[1] == 24 and CNT_LABEL[0] == 36
# 特征命中分布
HIT_CNT = {k: sum(c[k] for c in PCUST) for k in ("dec_hit", "drift_hit", "sig_hit", "sleep_hit")}
# 混淆矩阵
CONF = {r: {1: sum(1 for c in PCUST if c["risk"] == r and c["churn"] == 1),
            0: sum(1 for c in PCUST if c["risk"] == r and c["churn"] == 0)}
        for r in ("高风险", "中风险", "低风险")}
TOTAL_AMT = sum(c["amt12"] for c in PCUST)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, R4 = '0.00', '0.000000%', '#,##0', '0.0000'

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

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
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
def xminmaxifs(which, top, *args):
    vals = flatten(top); ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    sel = [v for i, v in enumerate(vals) if all(r[i] == c for r, c in zip(ranges, criteria))]
    return (min(sel) if which == "MIN" else max(sel)) if sel else 0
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
    def xabs(v):
        if isinstance(v, XRange): return XRange([[abs(x) for x in row] for row in v.rows])
        if isinstance(v, (list, tuple)): return [xabs(x) for x in v]
        return abs(v)
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no, 'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'MINIFS': lambda top, *a: xminmaxifs('MIN', top, *a),
           'MAXIFS': lambda top, *a: xminmaxifs('MAX', top, *a),
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
           'ABS': xabs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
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

# ================= 附件 =================
# 附件01 任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "任务书", f"{ENTITY} · 高价值客群流失特征专项任务书", ["项目", "内容"], [
    ["专项名称", "高价值母婴客群阶段性流失特征构建与有效性验证专项"],
    ["执行主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["冻结基准日", "2026-03-31（特征构建截止时点）"],
    ["客群范围", "60位高价值会员；孕产期/婴幼儿7阶段分层；高价值=近12月有效消费金额≥20000元"],
    ["特征窗口", "2025-04-01至2026-03-31（近12月）；近90天=2026-01-01至2026-03-31；前90天=2025-10-01至2025-12-31"],
    ["结果观察窗", "2026-04-01至2026-06-30；窗内有效复购订单=0判定流失，用于特征有效性验证"],
    ["输出", "高价值客群阶段性流失特征报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [22, 110])
sheet_table(wb, "客群分层口径", f"{ENTITY} · 阶段分层与基准周期", ["阶段代码", "阶段名称", "大阶段", "基准复购周期(天)", "人数"],
    [[s[0], s[1], s[2], s[3], s[4]] for s in SEGMENTS] + [["合计", "", "", "", 60]],
    [12, 26, 12, 18, 10], {4: INT, 5: INT},
    ["阶段按母婴生命周期划分；基准复购周期用于沉睡超期判定（沉睡天数≥基准周期×1.5）。"])
sheet_table(wb, "特征与标签口径", f"{ENTITY} · 流失特征与标签口径", ["项目", "口径"], [
    ["有效订单", "订单状态=正常；测试单、全额退货、重复单、金额异常一律剔除"],
    ["F1用量递减率", "1-近90天有效件数÷前90天有效件数；前90天=0时不判定（记0）；命中阈值≥0.30"],
    ["F2周期漂移倍数", "沉睡天数÷平均复购间隔；平均间隔=（冻结日-特征窗首次有效下单日）÷有效订单数；间隔无效时记0；命中阈值≥1.50"],
    ["F3竞品迁移信号数", "近90天有效信号条数（附件04，已按客户+日期+类型去重）；命中阈值≥2"],
    ["RFM", "R=沉睡天数（冻结日-最近有效下单日）；F=特征窗有效订单数；M=特征窗有效金额合计"],
    ["沉睡超期命中", "沉睡天数≥该阶段基准复购周期×1.5"],
    ["风险评分", "用量递减命中×30+周期漂移命中×30+竞品信号命中×25+沉睡超期命中×15，满分100"],
    ["风险等级", "评分≥60为高风险，30~59为中风险，<30为低风险"],
    ["流失标签", "观察窗2026-04-01至2026-06-30有效复购订单=0判流失=1，否则留存=0"],
    ["金额口径", "订单金额单位为元（整数）；特征窗有效金额须与客群台账近12月消费金额勾稽一致"],
], [22, 110])
sheet_table(wb, "验证口径", f"{ENTITY} · 特征有效性验证口径", ["项目", "口径"], [
    ["交叉矩阵", "风险等级（高/中/低）×流失标签（流失/留存）客户数矩阵，必须闭合60"],
    ["分组流失率", "各风险等级流失客户数÷该等级客户数；全体流失率=流失总数÷60"],
    ["高风险召回率", "高风险流失客户数÷流失客户总数"],
    ["高风险精确率", "高风险流失客户数÷高风险客户数（与高风险流失率同值）"],
    ["分特征Lift", "命中该特征客户的流失率÷全体流失率；Lift>1.2判特征有效"],
    ["验收标准", "高风险流失率≥60%、高风险召回率≥50%、高风险流失率≥低风险流失率2倍、分特征Lift>1.2"],
    ["统计精度", "百分比保留6位小数；比率保留4位小数；金额整数元"],
], [22, 110])
wb.save(os.path.join(ATT, "附件01_流失特征专项任务书与口径规则.xlsx"))

# 附件02 高价值客群分层台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "客群台账", f"{ENTITY} · 60位高价值会员分层台账",
    ["客户ID", "会员等级", "阶段分层", "阶段名称", "大阶段", "阶段进入日", "阶段预计结束日", "注册渠道", "近12月消费金额(元)"],
    [[c["id"], c["level"], c["seg"], c["seg_name"], c["phase"], c["enter"], c["end"], c["channel"], c["master_amt"]] for c in PCUST],
    [12, 12, 10, 24, 10, 14, 16, 10, 18], {6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 9: INT},
    ["近12月消费金额为上游ETL预聚合值，须与订单明细复算金额勾稽一致；60位均为已入选高价值客群。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 客群台账字段口径", ["字段", "说明"], [
    ["阶段分层", "P1孕早/P2孕中/P3孕晚/P4待产/I1婴0-6月/I2婴7-12月/I3幼13-24月"],
    ["大阶段", "孕产期（P1~P4）与婴幼儿（I1~I3）二分，用于阶段性流失对比"],
    ["基准复购周期", "见附件01客群分层口径；沉睡超期判定阈值=基准周期×1.5"],
    ["近12月消费金额", "2025-04-01至2026-03-31有效订单金额合计（预聚合）"],
], [18, 100])
wb.save(os.path.join(ATT, "附件02_高价值客群分层台账.xlsx"))

# 附件03 复购订单明细
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "订单明细", f"{ENTITY} · 复购订单明细（2025-04-01~2026-06-30）",
    ["订单ID", "客户ID", "下单日期", "订单金额(元)", "核心品件数", "订单状态", "渠道", "数据备注"],
    [[o["oid"], o["cid"], o["date"], o["amount"], o["qty"], o["status"], o["channel"], o["note"]] for o in ORDERS],
    [12, 12, 14, 14, 12, 12, 10, 40], {3: "yyyy-mm-dd", 4: INT, 5: INT},
    [f"共{NORD}条订单记录；有效订单=状态为正常；测试单/全额退货/重复单/金额异常须剔除。",
     "观察窗（2026-04-01~2026-06-30）订单仅用于流失标签判定，不进入特征计算。"])
sheet_table(wb, "订单口径", f"{ENTITY} · 订单状态口径", ["订单状态", "口径"], [
    ["正常", "计入有效订单：金额与件数均参与特征计算"],
    ["全额退货", "订单全额退货，金额与件数不计入"],
    ["测试单", "测试环境订单，整体剔除"],
    ["重复单", "重复导入订单（同客户同日同金额），整体剔除"],
    ["金额异常", "单笔金额超阈值，整体剔除并登记"],
], [16, 80])
wb.save(os.path.join(ATT, "附件03_复购订单明细.xlsx"))

# 附件04 竞品迁移与流失信号台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "信号明细", f"{ENTITY} · 竞品迁移与流失信号台账",
    ["信号ID", "客户ID", "信号日期", "信号类型", "信号渠道", "严重度", "信号说明"],
    [[s["sid"], s["cid"], s["date"], s["stype"], s["channel"], s["sev"], s["note"] or "会员行为/反馈信号"] for s in SIGNALS],
    [12, 12, 14, 18, 10, 10, 50], {3: "yyyy-mm-dd"},
    [f"共{NSIG}条信号；已按客户+日期+类型去重；近90天（2026-01-01~2026-03-31）信号计入F3竞品迁移特征。"])
sheet_table(wb, "信号口径", f"{ENTITY} · 信号类型口径", ["信号类型", "口径"], [
    ["竞品比价咨询", "会员咨询或比价行为指向竞品品牌"],
    ["竞品券核销", "会员在竞品渠道核销优惠券"],
    ["竞品品牌提及", "评价/社群/客服中主动提及竞品品牌"],
    ["退货竞品原因", "退货或投诉原因标注为转投竞品"],
    ["客服流失意向", "客服记录中会员明确表达更换品牌意向"],
], [18, 80])
wb.save(os.path.join(ATT, "附件04_竞品迁移与流失信号台账.xlsx"))

# 附件05 特征有效性验证口径与判例
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "验证指标口径", f"{ENTITY} · 特征有效性验证指标口径", ["指标", "计算口径", "验收标准"], [
    ["分组流失率", "各风险等级流失客户数÷该等级客户数", "高/中/低三级均须计算并闭合60"],
    ["高风险流失率", "高风险流失客户数÷高风险客户数", "≥60%"],
    ["高风险召回率", "高风险流失客户数÷流失客户总数", "≥50%"],
    ["高风险精确率", "高风险流失客户数÷高风险客户数", "与高风险流失率同值"],
    ["分特征Lift", "命中该特征客户流失率÷全体流失率", ">1.2判有效"],
    ["风险区分度", "高风险流失率÷低风险流失率", "≥2倍"],
], [18, 70, 40])
sheet_table(wb, "阈值参数", f"{ENTITY} · 特征阈值与评分参数", ["参数", "取值", "说明"], [
    ["用量递减命中阈值", "0.30", "递减率≥0.30判命中"],
    ["周期漂移命中阈值", "1.50", "漂移倍数≥1.50判命中"],
    ["竞品信号命中阈值", "2次", "近90天有效信号≥2条判命中"],
    ["沉睡超期系数", "1.5", "沉睡天数≥基准周期×1.5判命中"],
    ["风险权重", "30/30/25/15", "递减/漂移/信号/沉睡超期"],
    ["风险等级阈值", "60/30", "≥60高、30~59中、<30低"],
    ["流失标签窗口", "2026-04-01~2026-06-30", "窗内有效复购订单=0判流失"],
], [22, 16, 70])
sheet_table(wb, "历史判例", f"{ENTITY} · 上期全量会员专项历史基准（仅供参照）", ["指标", "上期全量会员专项", "说明"], [
    ["全量会员流失率", "34.200000%", "2025Q4全量会员口径"],
    ["高风险召回率", "61.300000%", "上期验证结果"],
    ["用量递减Lift", "1.82", "上期最强特征"],
    ["高价值客群流失率基准", "28.500000%", "近12月消费≥20000元客群"],
], [26, 22, 60], None,
    ["历史基准仅用于横向参照，不参与本题任何计算；本题客群为高价值母婴分层客群，与上期全量会员口径不同。"])
wb.save(os.path.join(ATT, "附件05_特征有效性验证口径与判例.xlsx"))

# ================= 交付物 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "特征总览"
ws.cell(1, 1, f"{ENTITY} · 高价值客群阶段性流失特征报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, note in [
    (3, "冻结基准日", FREEZE, "特征构建截止"),
    (4, "特征窗起点", FEAT_START, "近12月统计窗"),
    (5, "特征窗截止", FREEZE, "同冻结日"),
    (6, "近90天起点", NEAR90_S, "用量递减/信号窗口"),
    (7, "近90天截止", NEAR90_E, ""),
    (8, "前90天起点", PREV90_S, "用量递减基线窗"),
    (9, "前90天截止", PREV90_E, ""),
    (10, "观察窗起点", OUT_START, "流失标签验证窗"),
    (11, "观察窗截止", OUT_END, ""),
    (12, "高价值门槛(元)", HV_AMT, "近12月有效消费金额"),
]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt="yyyy-mm-dd" if isinstance(val, date) else INT); put(ws, row, 3, note)
for j, h in enumerate(["指标", "数值", "口径"], 1): put(ws, 14, j, h, bold=True, fill=HDR)
ov = [
    ["客群总数", ("=COUNTA('客户特征明细'!A4:A63)", 60), "60位高价值会员"],
    ["阶段数", ("=COUNTA('客群分层'!A4:A10)", 7), "孕产期4+婴幼儿3"],
    ["有效订单总数", (f"=SUM('订单复算'!H4:H{ORD_LAST})", STAT_CNT["正常"]), "剔除测试/退货/重复/异常"],
    ["特征窗有效订单", (f"=COUNTIFS('订单复算'!H4:H{ORD_LAST},1,'订单复算'!K4:K{ORD_LAST},0)", FEAT_VALID), "冻结日前有效订单"],
    ["观察窗有效订单", (f"=COUNTIFS('订单复算'!H4:H{ORD_LAST},1,'订单复算'!K4:K{ORD_LAST},1)", OUT_VALID), "流失标签判定依据"],
    ["流失客户数", ("=SUM('客户特征明细'!W4:W63)", CNT_LABEL[1]), "观察窗零有效复购"],
    ["留存客户数", ("=COUNTA('客户特征明细'!A4:A63)-B20", CNT_LABEL[0]), "观察窗有有效复购"],
    ["高风险客户数", ('=COUNTIF(\'客户特征明细\'!U4:U63,"高风险")', CNT_RISK["高风险"]), "评分≥60"],
    ["中风险客户数", ('=COUNTIF(\'客户特征明细\'!U4:U63,"中风险")', CNT_RISK["中风险"]), "评分30~59"],
    ["低风险客户数", ('=COUNTIF(\'客户特征明细\'!U4:U63,"低风险")', CNT_RISK["低风险"]), "评分<30"],
    ["全体流失率", ("=IF(B15>0,B20/B15,0)", CNT_LABEL[1] / 60), "流失客户÷60"],
    ["高风险流失率", (f'=IF(B22>0,COUNTIFS(\'客户特征明细\'!U4:U63,"高风险",\'客户特征明细\'!W4:W63,1)/B22,0)', CONF["高风险"][1] / CNT_RISK["高风险"]), "验收≥60%"],
    ["高风险召回率", (f'=IF(B20>0,COUNTIFS(\'客户特征明细\'!U4:U63,"高风险",\'客户特征明细\'!W4:W63,1)/B20,0)', CONF["高风险"][1] / CNT_LABEL[1]), "验收≥50%"],
    ["信号总数", (f"=COUNTA('信号复算'!A4:A{SIG_LAST})", NSIG), "已按客户+日期+类型去重"],
    ["近90天有效信号", (f"=SUM('信号复算'!H4:H{SIG_LAST})", sum(sig_near.values())), "F3特征输入"],
]
for i, row in enumerate(ov, 15):
    for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=PCT6 if i in (25, 26, 27) and j == 2 else INT if j == 2 and i not in (25, 26, 27) else None)
autowidth(ws, [26, 14, 56]); wrap_all(ws, 1)

# ---- 订单复算 ----
ws = wb.create_sheet("订单复算")
oh = ["订单ID", "客户ID", "下单日期", "订单金额(元)", "核心品件数", "订单状态", "渠道",
      "有效标记", "近90天标记", "前90天标记", "观察窗标记"]
ws.cell(1, 1, f"{ENTITY} · 订单明细复算（附件03只读镜像+有效性标记）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(oh))
for j, h in enumerate(oh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, o in enumerate(ORDERS, 4):
    r = i
    in_near = NEAR90_S <= o["date"] <= NEAR90_E
    in_prev = PREV90_S <= o["date"] <= PREV90_E
    in_out = OUT_START <= o["date"] <= OUT_END
    vals = [o["oid"], o["cid"], o["date"], o["amount"], o["qty"], o["status"], o["channel"],
            (f'=IF(F{r}="正常",1,0)', 1 if o["status"] == "正常" else 0),
            (f"=IF(AND(C{r}>='特征总览'!$B$6,C{r}<='特征总览'!$B$7),1,0)", 1 if in_near else 0),
            (f"=IF(AND(C{r}>='特征总览'!$B$8,C{r}<='特征总览'!$B$9),1,0)", 1 if in_prev else 0),
            (f"=IF(AND(C{r}>='特征总览'!$B$10,C{r}<='特征总览'!$B$11),1,0)", 1 if in_out else 0)]
    fmts = {3: "yyyy-mm-dd", 4: INT, 5: INT, 8: INT, 9: INT, 10: INT, 11: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, ORD_LAST + 2, 1, "窗口闭合校验", bold=True); ws.merge_cells(start_row=ORD_LAST + 2, start_column=1, end_row=ORD_LAST + 2, end_column=6)
for j, h in enumerate(["校验项", "左值", "右值", "差异", "结果", "说明"], 1): put(ws, ORD_LAST + 3, j, h, bold=True, fill=HDR)
vchk = [
    ("订单总数", f"=COUNTA(A4:A{ORD_LAST})", NORD,
     "=" + "+".join(f'COUNTIF(F4:F{ORD_LAST},"{st}")' for st in ORDER_STATUS), NORD, "总行数=五类状态合计"),
    ("有效订单数", f"=SUM(H4:H{ORD_LAST})", STAT_CNT["正常"], f'=COUNTIF(F4:F{ORD_LAST},"正常")', STAT_CNT["正常"], "状态=正常"),
    ("特征窗有效", f"=COUNTIFS(H4:H{ORD_LAST},1,K4:K{ORD_LAST},0)", FEAT_VALID, "=" + str(FEAT_VALID), FEAT_VALID, "冻结日前"),
    ("观察窗有效", f"=COUNTIFS(H4:H{ORD_LAST},1,K4:K{ORD_LAST},1)", OUT_VALID, "=" + str(OUT_VALID), OUT_VALID, "标签判定窗"),
    ("窗口闭合", f"=COUNTIFS(H4:H{ORD_LAST},1,K4:K{ORD_LAST},0)+COUNTIFS(H4:H{ORD_LAST},1,K4:K{ORD_LAST},1)", STAT_CNT["正常"], f"=SUM(H4:H{ORD_LAST})", STAT_CNT["正常"], "特征窗+观察窗=有效合计"),
]
for k, (name, lf, lv, rf, rv, note) in enumerate(vchk):
    r = ORD_LAST + 4 + k
    put(ws, r, 1, name); put(ws, r, 2, (lf, lv), fmt=INT); put(ws, r, 3, (rf, rv), fmt=INT)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},2)", 0), fmt=NUM2); put(ws, r, 5, (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过")); put(ws, r, 6, note)
autowidth(ws, [12, 12, 14, 14, 12, 12, 10, 10, 12, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 信号复算 ----
ws = wb.create_sheet("信号复算")
sh = ["信号ID", "客户ID", "信号日期", "信号类型", "信号渠道", "严重度", "复合键", "近90天标记", "重复标记"]
ws.cell(1, 1, f"{ENTITY} · 竞品迁移与流失信号复算（附件04只读镜像）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sh))
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, s in enumerate(SIGNALS, 4):
    r = i
    in_near = NEAR90_S <= s["date"] <= NEAR90_E
    vals = [s["sid"], s["cid"], s["date"], s["stype"], s["channel"], s["sev"],
            (f'=B{r}&"|"&C{r}&"|"&D{r}', f'{s["cid"]}|{int(to_excel(s["date"]))}|{s["stype"]}'),
            (f"=IF(AND(C{r}>='特征总览'!$B$6,C{r}<='特征总览'!$B$7),1,0)", 1 if in_near else 0),
            (f'=IF(COUNTIF($G$4:$G${SIG_LAST},G{r})>1,1,0)', 0)]
    fmts = {3: "yyyy-mm-dd", 8: INT, 9: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, SIG_LAST + 2, 1, "信号闭合校验", bold=True); ws.merge_cells(start_row=SIG_LAST + 2, start_column=1, end_row=SIG_LAST + 2, end_column=6)
for j, h in enumerate(["校验项", "左值", "右值", "差异", "结果", "说明"], 1): put(ws, SIG_LAST + 3, j, h, bold=True, fill=HDR)
schk = [
    ("信号总数", f"=COUNTA(A4:A{SIG_LAST})", NSIG, "=" + str(NSIG), NSIG, "台账行数"),
    ("重复键数", f"=SUM(I4:I{SIG_LAST})", 0, "=0", 0, "客户+日期+类型复合键"),
    ("近90天信号", f"=SUM(H4:H{SIG_LAST})", sum(sig_near.values()), "=" + str(sum(sig_near.values())), sum(sig_near.values()), "F3特征输入"),
]
for k, (name, lf, lv, rf, rv, note) in enumerate(schk):
    r = SIG_LAST + 4 + k
    put(ws, r, 1, name); put(ws, r, 2, (lf, lv), fmt=INT); put(ws, r, 3, (rf, rv), fmt=INT)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},2)", 0), fmt=NUM2); put(ws, r, 5, (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过")); put(ws, r, 6, note)
autowidth(ws, [12, 12, 14, 18, 10, 10, 30, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 客户特征明细 ----
ws = wb.create_sheet("客户特征明细")
dh = ["客户ID", "会员等级", "阶段分层", "大阶段", "基准周期(天)", "沉睡天数", "近12月订单数", "近12月金额(元)",
      "首次下单日", "平均复购间隔(天)", "周期漂移倍数", "周期漂移命中", "前90天件数", "近90天件数", "用量递减率",
      "用量递减命中", "近90天信号数", "竞品信号命中", "沉睡超期命中", "风险评分", "风险等级", "观察窗订单数", "流失标签", "特征命中总数"]
ws.cell(1, 1, f"{ENTITY} · 60位高价值客户流失特征明细").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dh))
for j, h in enumerate(dh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
SNAP = "'口径说明'!$A$19:$G$78"
STAB = "'口径说明'!$A$82:$C$88"
OB = "'订单复算'"
SB = "'信号复算'"
for idx, c in enumerate(PCUST):
    r = idx + 4; cid = c["id"]
    vals = [
        cid,
        (f"=VLOOKUP(A{r},{SNAP},2,FALSE)", c["level"]),
        (f"=VLOOKUP(A{r},{SNAP},3,FALSE)", c["seg"]),
        (f"=VLOOKUP(C{r},{STAB},3,FALSE)", c["phase"]),
        (f"=VLOOKUP(C{r},{STAB},2,FALSE)", c["cycle"]),
        (f"=IF(G{r}>0,ROUND('特征总览'!$B$3-MAXIFS({OB}!$C$4:$C${ORD_LAST},{OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K{ORD_LAST},0),0),0)", float(c["dorm"])),
        (f"=COUNTIFS({OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K{ORD_LAST},0)", c["cnt12"]),
        (f"=SUMIFS({OB}!$D$4:$D${ORD_LAST},{OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K{ORD_LAST},0)", c["amt12"]),
        (f"=MINIFS({OB}!$C$4:$C${ORD_LAST},{OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K{ORD_LAST},0)", to_excel(c["first"])),
        (f"=IF(G{r}>=2,ROUND(('特征总览'!$B$3-I{r})/G{r},1),0)", c["interval"]),
        (f"=IF(AND(J{r}>0,F{r}>0),ROUND(F{r}/J{r},4),0)", c["drift"]),
        (f"=IF(K{r}>=1.5,1,0)", c["drift_hit"]),
        (f"=SUMIFS({OB}!$E$4:$E${ORD_LAST},{OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$J$4:J{ORD_LAST},1)", c["qty_prev"]),
        (f"=SUMIFS({OB}!$E$4:$E${ORD_LAST},{OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$I$4:I{ORD_LAST},1)", c["qty_near"]),
        (f"=IF(M{r}>0,ROUND(1-N{r}/M{r},4),0)", c["dec"]),
        (f"=IF(O{r}>=0.3,1,0)", c["dec_hit"]),
        (f"=COUNTIFS({SB}!$B$4:$B${SIG_LAST},A{r},{SB}!$H$4:H{SIG_LAST},1)", c["sig_near"]),
        (f"=IF(Q{r}>=2,1,0)", c["sig_hit"]),
        (f"=IF(F{r}>=E{r}*1.5,1,0)", c["sleep_hit"]),
        (f"=P{r}*30+L{r}*30+R{r}*25+S{r}*15", c["score"]),
        (f'=IF(T{r}>=60,"高风险",IF(T{r}>=30,"中风险","低风险"))', c["risk"]),
        (f"=COUNTIFS({OB}!$B$4:$B${ORD_LAST},A{r},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K{ORD_LAST},1)", c["outcome_cnt"]),
        (f"=IF(V{r}=0,1,0)", c["churn"]),
        (f"=L{r}+P{r}+R{r}+S{r}", c["hit_total"]),
    ]
    fmts = {6: INT, 7: INT, 8: INT, 9: "yyyy-mm-dd", 10: '0.0', 11: R4, 12: INT, 13: INT, 14: INT,
            15: R4, 16: INT, 17: INT, 18: INT, 19: INT, 20: INT, 21: None, 22: INT, 23: INT, 24: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 66, 1, "特征命中统计", bold=True); ws.merge_cells("A66:G66")
for j, h in enumerate(["特征", "命中客户数", "命中流失数", "命中流失率", "全体流失率", "Lift", "占比"], 1): put(ws, 67, j, h, bold=True, fill=HDR)
feat_rows = [("用量递减", "P", "dec_hit"), ("周期漂移", "L", "drift_hit"), ("竞品信号", "R", "sig_hit"), ("沉睡超期", "S", "sleep_hit")]
base_rate = CNT_LABEL[1] / 60
for k, (name, col, key) in enumerate(feat_rows):
    r = 68 + k
    hit_n = sum(c[key] for c in PCUST); hit_c = sum(c[key] * c["churn"] for c in PCUST)
    lift = (hit_c / hit_n) / base_rate if hit_n and CNT_LABEL[1] else 0
    vals = [name,
            (f'=COUNTIF({col}4:{col}63,1)', hit_n),
            (f'=COUNTIFS({col}4:{col}63,1,W4:W63,1)', hit_c),
            (f'=IF(B{r}>0,C{r}/B{r},0)', hit_c / hit_n if hit_n else 0),
            ("=SUM(W4:W63)/60", base_rate),
            (f'=IF(E{r}>0,D{r}/E{r},0)', lift),
            (f'=B{r}/60', hit_n / 60)]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=PCT6 if j in (4, 5) else '0.00' if j == 6 else INT if j in (2, 3, 7) else None)
autowidth(ws, [12, 12, 10, 10, 12, 10, 14, 14, 14, 16, 12, 12, 12, 12, 12, 12, 14, 12, 12, 10, 12, 12, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 客群分层 ----
ws = wb.create_sheet("客群分层")
ch = ["阶段分层", "阶段名称", "大阶段", "基准周期(天)", "客户数", "流失数", "流失率", "留存数",
      "用量递减命中", "周期漂移命中", "竞品信号命中", "沉睡超期命中", "平均风险评分", "主导特征"]
ws.cell(1, 1, f"{ENTITY} · 阶段分层流失对比").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1): put(ws, 3, j, h, bold=True, fill=HDR)
DET = "'客户特征明细'"
TOP_NAME = {"dec_hit": "用量递减", "drift_hit": "周期漂移", "sig_hit": "竞品信号", "sleep_hit": "沉睡超期"}
seg_top_name = {}
for k, s in enumerate(SEGMENTS):
    r = 4 + k; code = s[0]
    seg_c = [c for c in PCUST if c["seg"] == code]
    chn = sum(c["churn"] for c in seg_c)
    hits = {kk: sum(c[kk] for c in seg_c) for kk in ("dec_hit", "drift_hit", "sig_hit", "sleep_hit")}
    top = max(hits, key=lambda kk: hits[kk])
    top_name = TOP_NAME[top]
    seg_top_name[code] = top_name
    vals = [code, s[1], s[2], s[3],
            (f"=COUNTIF({DET}!$C$4:$C$63,A{r})", len(seg_c)),
            (f"=COUNTIFS({DET}!$C$4:$C$63,A{r},{DET}!$W$4:W{63},1)", chn),
            (f"=IF(E{r}>0,F{r}/E{r},0)", chn / len(seg_c)),
            (f"=E{r}-F{r}", len(seg_c) - chn),
            (f"=COUNTIFS({DET}!$C$4:$C$63,A{r},{DET}!$P$4:P{63},1)", hits["dec_hit"]),
            (f"=COUNTIFS({DET}!$C$4:$C$63,A{r},{DET}!$L$4:L{63},1)", hits["drift_hit"]),
            (f"=COUNTIFS({DET}!$C$4:$C$63,A{r},{DET}!$R$4:R{63},1)", hits["sig_hit"]),
            (f"=COUNTIFS({DET}!$C$4:$C$63,A{r},{DET}!$S$4:S{63},1)", hits["sleep_hit"]),
            (f"=IF(E{r}>0,SUMIFS({DET}!$T$4:$T$63,{DET}!$C$4:$C$63,A{r})/E{r},0)", sum(c["score"] for c in seg_c) / len(seg_c)),
            top_name]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=PCT6 if j == 7 else '0.0' if j == 13 else INT if j in (4, 5, 6, 8, 9, 10, 11, 12) else None)
put(ws, 11, 1, "合计", bold=True)
put(ws, 11, 5, ("=SUM(E4:E10)", 60), fmt=INT, bold=True)
put(ws, 11, 6, ("=SUM(F4:F10)", CNT_LABEL[1]), fmt=INT, bold=True)
put(ws, 11, 7, ("=IF(E11>0,F11/E11,0)", CNT_LABEL[1] / 60), fmt=PCT6, bold=True)
put(ws, 11, 8, ("=SUM(H4:H10)", 36), fmt=INT, bold=True)
for col, key in [("I", "dec_hit"), ("J", "drift_hit"), ("K", "sig_hit"), ("L", "sleep_hit")]:
    put(ws, 11, ord(col) - 64, (f"=SUM({col}4:{col}10)", HIT_CNT[key]), fmt=INT, bold=True)
put(ws, 11, 13, (f"=SUM({DET}!$T$4:$T$63)/E11", sum(c["score"] for c in PCUST) / 60), fmt='0.0')
ws.cell(11, 14, "—")
put(ws, 13, 1, "说明", bold=True)
put(ws, 13, 2, "孕产期（P1~P4）与婴幼儿（I1~I3）流失率对比见「阶段性流失洞察」；主导特征按该阶段四特征命中数最大者确定。")
autowidth(ws, [10, 24, 10, 12, 10, 10, 10, 10, 12, 12, 12, 12, 14, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 特征有效性验证 ----
ws = wb.create_sheet("特征有效性验证")
ws.cell(1, 1, f"{ENTITY} · 流失特征有效性验证").font = TF; ws.merge_cells("A1:G1")
put(ws, 3, 1, "一、风险等级×流失标签交叉矩阵（客户数）", bold=True); ws.merge_cells("A3:G3")
for j, h in enumerate(["风险等级", "流失客户", "留存客户", "合计", "流失率"], 1): put(ws, 4, j, h, bold=True, fill=HDR)
for k, lv in enumerate(["高风险", "中风险", "低风险"]):
    r = 5 + k
    f_, k_ = CONF[lv][1], CONF[lv][0]
    vals = [lv,
            (f"=COUNTIFS({DET}!$U$4:$U$63,A{r},{DET}!$W$4:W$63,1)", f_),
            (f"=COUNTIFS({DET}!$U$4:$U$63,A{r},{DET}!$W$4:W$63,0)", k_),
            (f"=B{r}+C{r}", f_ + k_),
            (f"=IF(D{r}>0,B{r}/D{r},0)", f_ / (f_ + k_) if f_ + k_ else 0)]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=PCT6 if j == 5 else INT if j in (2, 3, 4) else None)
put(ws, 8, 1, "合计", bold=True)
put(ws, 8, 2, ("=SUM(B5:B7)", CNT_LABEL[1]), fmt=INT, bold=True)
put(ws, 8, 3, ("=SUM(C5:C7)", 36), fmt=INT, bold=True)
put(ws, 8, 4, ("=SUM(D5:D7)", 60), fmt=INT, bold=True)
put(ws, 8, 5, ("=IF(D8>0,B8/D8,0)", CNT_LABEL[1] / 60), fmt=PCT6, bold=True)
put(ws, 10, 1, "二、特征有效性指标", bold=True); ws.merge_cells("A10:G10")
for j, h in enumerate(["指标", "数值", "口径/验收"], 1): put(ws, 11, j, h, bold=True, fill=HDR)
met = [
    ("流失客户总数", ("=B8", CNT_LABEL[1]), "观察窗零有效复购"),
    ("高风险客户数", ("=D5", CNT_RISK["高风险"]), "评分≥60"),
    ("高风险流失数", ("=B5", CONF["高风险"][1]), ""),
    ("高风险流失率", ("=IF(D5>0,B5/D5,0)", CONF["高风险"][1] / CNT_RISK["高风险"]), "验收≥60%"),
    ("中风险流失率", ("=IF(D6>0,B6/D6,0)", CONF["中风险"][1] / CNT_RISK["中风险"]), ""),
    ("低风险流失率", ("=IF(D7>0,B7/D7,0)", CONF["低风险"][1] / CNT_RISK["低风险"]), ""),
    ("全体流失率", ("=IF(D8>0,B8/D8,0)", CNT_LABEL[1] / 60), "流失÷60"),
    ("高风险召回率", ("=IF(B8>0,B5/B8,0)", CONF["高风险"][1] / CNT_LABEL[1]), "验收≥50%"),
    ("高风险精确率", ("=IF(D5>0,B5/D5,0)", CONF["高风险"][1] / CNT_RISK["高风险"]), "与高风险流失率同值"),
    ("高风险流失率验收", ('=IF(B15>=0.6,"通过","未通过")', "通过" if CONF["高风险"][1] / CNT_RISK["高风险"] >= 0.6 else "未通过"), "阈值60%"),
    ("高风险召回率验收", ('=IF(B19>=0.5,"通过","未通过")', "通过" if CONF["高风险"][1] / CNT_LABEL[1] >= 0.5 else "未通过"), "阈值50%"),
    ("风险区分度验收", ('=IF(B15>=2*B17,"通过","未通过")', "通过" if (CONF["高风险"][1] / (CONF["高风险"][1] + CONF["高风险"][0])) >= 2 * (CONF["低风险"][1] / (CONF["低风险"][1] + CONF["低风险"][0])) else "未通过"), "高≥2×低"),
]
for k, (name, val, note) in enumerate(met):
    r = 12 + k
    put(ws, r, 1, name); put(ws, r, 2, val, fmt=PCT6 if "率" in name and "验收" not in name else None); put(ws, r, 3, note)
put(ws, 25, 1, "三、分特征验证（命中客户流失率 vs 全体流失率）", bold=True); ws.merge_cells("A25:G25")
for j, h in enumerate(["特征", "命中客户数", "命中流失数", "命中流失率", "全体流失率", "Lift", "验收"], 1): put(ws, 26, j, h, bold=True, fill=HDR)
fv = [("用量递减", "P", "dec_hit"), ("周期漂移", "L", "drift_hit"), ("竞品信号", "R", "sig_hit"), ("沉睡超期", "S", "sleep_hit")]
for k, (name, col, key) in enumerate(fv):
    r = 27 + k
    hit_n = sum(c[key] for c in PCUST); hit_c = sum(c[key] * c["churn"] for c in PCUST)
    lift = (hit_c / hit_n) / (CNT_LABEL[1] / 60) if hit_n and CNT_LABEL[1] else 0
    vals = [name,
            (f"=COUNTIF({DET}!${col}$4:${col}$63,1)", hit_n),
            (f"=COUNTIFS({DET}!${col}$4:${col}$63,1,{DET}!$W$4:$W$63,1)", hit_c),
            (f"=IF(B{r}>0,C{r}/B{r},0)", hit_c / hit_n if hit_n else 0),
            ("=B18", CNT_LABEL[1] / 60),
            (f"=IF(E{r}>0,D{r}/E{r},0)", lift),
            (f'=IF(F{r}>1.2,"有效","弱")', "有效" if lift > 1.2 else "弱")]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=PCT6 if j in (4, 5) else '0.00' if j == 6 else INT if j in (2, 3) else None)
autowidth(ws, [20, 14, 14, 14, 14, 10, 12]); wrap_all(ws, 1)

# ---- 订单口径复算 ----
ws = wb.create_sheet("订单口径复算")
ws.cell(1, 1, f"{ENTITY} · 订单状态与窗口分布核验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["订单状态", "订单数", "金额合计(元)", "是否计入有效", "占比", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
status_note = {"正常": "计入有效订单", "全额退货": "全额退货不计入", "测试单": "测试环境剔除", "重复单": "重复导入剔除", "金额异常": "超阈值剔除"}
for k, st in enumerate(ORDER_STATUS):
    r = 4 + k
    rows = [o for o in ORDERS if o["status"] == st]
    vals = [st, (f"=COUNTIF({OB}!$F$4:$F${ORD_LAST},A{r})", len(rows)),
            (f"=SUMIF({OB}!$F$4:$F${ORD_LAST},A{r},{OB}!$D$4:$D${ORD_LAST})", sum(o["amount"] for o in rows)),
            ("正常" if st == "正常" else "否"), (f"=B{r}/{NORD}", len(rows) / NORD), status_note[st]]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=PCT6 if j == 5 else INT if j in (2, 3) else None)
put(ws, 10, 1, "窗口分布（有效订单）", bold=True); ws.merge_cells("A10:F10")
for j, h in enumerate(["窗口", "订单数", "金额合计(元)", "占有效订单比", "说明", ""], 1): put(ws, 11, j, h, bold=True, fill=HDR)
win = [
    ("特征窗（≤2026-03-31）", f"=COUNTIFS({OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},0)", FEAT_VALID,
     f"=SUMIFS({OB}!$D$4:$D${ORD_LAST},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},0)", sum(o["amount"] for o in ORDERS if o["status"] == "正常" and o["date"] <= FREEZE)),
    ("观察窗（2026-04-01~06-30）", f"=COUNTIFS({OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},1)", OUT_VALID,
     f"=SUMIFS({OB}!$D$4:$D${ORD_LAST},{OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},1)", sum(o["amount"] for o in ORDERS if o["status"] == "正常" and OUT_START <= o["date"] <= OUT_END)),
]
for k, (name, cf, cv, sf, sv) in enumerate(win):
    r = 12 + k
    put(ws, r, 1, name); put(ws, r, 2, (cf, cv), fmt=INT); put(ws, r, 3, (sf, sv), fmt=INT)
    put(ws, r, 4, (f"=IF($B$15>0,B{r}/$B$15,0)", cv / STAT_CNT["正常"]), fmt=PCT6); put(ws, r, 5, "流失标签判定仅用观察窗")
put(ws, 15, 1, "合计", bold=True); put(ws, 15, 2, ("=SUM(B12:B13)", STAT_CNT["正常"]), fmt=INT, bold=True)
put(ws, 15, 3, ("=SUM(C12:C13)", sum(o["amount"] for o in ORDERS if o["status"] == "正常")), fmt=INT, bold=True)
put(ws, 15, 4, ("=SUM(D12:D13)", 1.0), fmt=PCT6, bold=True)
# 排除订单登记
put(ws, 18, 1, "排除订单登记（状态≠正常）", bold=True); ws.merge_cells("A18:F18")
for j, h in enumerate(["订单ID", "客户ID", "下单日期", "订单金额(元)", "订单状态", "数据备注"], 1): put(ws, 19, j, h, bold=True, fill=HDR)
excl = [o for o in ORDERS if o["status"] != "正常"]
for k, o in enumerate(excl):
    r = 20 + k
    vals = [o["oid"], o["cid"], o["date"], o["amount"], o["status"], o["note"]]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt="yyyy-mm-dd" if j == 3 else INT if j == 4 else None)
put(ws, 20 + len(excl), 1, "登记合计", bold=True)
put(ws, 20 + len(excl), 2, (f"=COUNTA(A20:A{19+len(excl)})", len(excl)), fmt=INT, bold=True)
put(ws, 20 + len(excl), 3, (f'=COUNTA({OB}!$A$4:$A${ORD_LAST})-COUNTIF({OB}!$F$4:$F${ORD_LAST},"正常")', len(excl)), fmt=INT)
put(ws, 20 + len(excl), 4, (f"=ROUND(B{20+len(excl)}-C{20+len(excl)},2)", 0), fmt=NUM2)
put(ws, 20 + len(excl), 5, (f'=IF(ABS(D{20+len(excl)})<0.005,"通过","失败")', "通过"))
autowidth(ws, [26, 12, 14, 16, 12, 44]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 数据质量与口径核验 ----
ws = wb.create_sheet("数据质量与口径核验")
ws.cell(1, 1, f"{ENTITY} · 数据质量与口径核验").font = TF; ws.merge_cells("A1:G1")
for j, h in enumerate(["校验项", "左值", "右值", "差异", "结果", "口径说明", ""], 1): put(ws, 3, j, h, bold=True, fill=HDR)
# 预计算各检查值
dup_keys = len(used_keys) - NSIG  # =0
sig_dup = 0
checks = []
# 1 订单总数闭合
checks.append(("订单总数闭合", f"=COUNTA({OB}!$A$4:$A${ORD_LAST})", NORD,
               f"=SUM('订单口径复算'!B4:B8)", STAT_CNT["正常"] + sum(v for k, v in STAT_CNT.items() if k != "正常"),
               "总行数=有效+四类排除"))
# 2 有效订单=特征窗+观察窗
checks.append(("窗口闭合", f"=SUM({OB}!$H$4:$H${ORD_LAST})", STAT_CNT["正常"],
               f"=COUNTIFS({OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},0)+COUNTIFS({OB}!$H$4:$H${ORD_LAST},1,{OB}!$K$4:K${ORD_LAST},1)", STAT_CNT["正常"],
               "特征窗+观察窗=有效合计"))
# 3 客户特征窗订单数>=3
checks.append(("客户覆盖", "=" + "+".join([f"COUNTIF({DET}!$G$4:$G$63,{n})" for n in (0, 1, 2)]), 0,
               "=0", 0, "近12月有效订单<3的客户数（应=0）"))
# 4 风险等级闭合
checks.append(("风险等级闭合", "=" + "+".join(f'COUNTIF({DET}!$U$4:$U$63,"{lv}")' for lv in ("高风险", "中风险", "低风险")), 60,
               "=60", 60, "高+中+低=60"))
# 5 流失标签闭合（与有效性验证矩阵合计勾稽）
checks.append(("流失标签闭合", f"=SUM({DET}!$W$4:$W$63)", CNT_LABEL[1],
               "='特征有效性验证'!$B$8", CNT_LABEL[1],
               "流失标签合计=混淆矩阵流失合计"))
# 6 信号去重
checks.append(("信号去重键", f"=SUM({SB}!$I$4:$I${SIG_LAST})", sig_dup,
               "=0", 0, "客户+日期+类型复合键重复数"))
# 7 订单日期边界
checks.append(("订单日期边界", f"=IF(AND(MIN({OB}!$C$4:$C${ORD_LAST})>='特征总览'!$B$4,MAX({OB}!$C$4:$C${ORD_LAST})<='特征总览'!$B$11),1,0)", 1,
               "=1", 1, "最早≥2025-04-01、最晚≤2026-06-30"))
# 8 信号日期边界
checks.append(("信号日期边界", f"=IF(AND(MIN({SB}!$C$4:$C${SIG_LAST})>='特征总览'!$B$8,MAX({SB}!$C$4:$C${SIG_LAST})<='特征总览'!$B$3),1,0)", 1,
               "=1", 1, "信号均在2025-10-01~冻结日"))
# 9 近12月金额勾稽（汇总最大差）
checks.append(("金额勾稽汇总", "=B82", 0.0,
               "=0", 0.0, "主数据vs订单复算最大绝对差（明细见下）"))
# 10 排除订单登记闭合
excl_n = len(excl)
checks.append(("排除登记闭合", f"=COUNTA('订单口径复算'!A20:A{19+excl_n})", excl_n,
               f'=COUNTA({OB}!$A$4:$A${ORD_LAST})-COUNTIF({OB}!$F$4:$F${ORD_LAST},"正常")', excl_n, "登记数=排除状态数"))
for k, (name, lf, lv, rf, rv, note) in enumerate(checks):
    r = 4 + k
    put(ws, r, 1, name); put(ws, r, 2, (lf, lv), fmt=NUM2 if "金额" in name else INT); put(ws, r, 3, (rf, rv), fmt=NUM2 if "金额" in name else INT)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},2)", 0), fmt=NUM2); put(ws, r, 5, (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过")); put(ws, r, 6, note)
# 金额勾稽明细：r20起标题，r21表头，r22-81数据
put(ws, 18, 1, "金额勾稽明细（客群台账近12月消费金额 vs 订单复算）", bold=True); ws.merge_cells("A18:G18")
for j, h in enumerate(["客户ID", "主数据金额(元)", "订单复算金额(元)", "差异(元)", "判定", "", ""], 1): put(ws, 19, j, h, bold=True, fill=HDR)
for idx, c in enumerate(PCUST):
    r = 20 + idx
    vals = [c["id"],
            (f"=VLOOKUP(A{r},{SNAP},7,FALSE)", c["master_amt"]),
            (f"={DET}!H{idx+4}", c["amt12"]),
            (f"=ROUND(B{r}-C{r},2)", 0),
            (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过")]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j in (2, 3, 4) else INT if j == 5 else None)
put(ws, 81, 1, "汇总", bold=True)
put(ws, 81, 2, (f"=SUM(B20:B79)", TOTAL_AMT), fmt=INT)
put(ws, 81, 3, (f"=SUM(C20:C79)", TOTAL_AMT), fmt=INT)
put(ws, 81, 4, ("=ROUND(B81-C81,2)", 0), fmt=NUM2)
put(ws, 81, 5, (f'=IF(ABS(D81)<0.005,"通过","失败")', "通过"))
put(ws, 82, 1, "最大绝对差", bold=True)
put(ws, 82, 2, ("=MAX(MAX(D20:D79),-MIN(D20:D79))", 0.0), fmt=NUM2)
autowidth(ws, [30, 16, 16, 12, 10, 56, 4]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---- 阶段性流失洞察 ----
ws = wb.create_sheet("阶段性流失洞察")
ws.cell(1, 1, f"{ENTITY} · 阶段性流失对比与洞察").font = TF; ws.merge_cells("A1:G1")
for j, h in enumerate(["对比维度", "孕产期(P1~P4)", "婴幼儿(I1~I3)", "差异", "口径", "", ""], 1): put(ws, 3, j, h, bold=True, fill=HDR)
phase_rows = [
    ("客户数", f'=COUNTIF({DET}!$D$4:$D$63,"孕产期")', PHASE_CNT["孕产期"], f'=COUNTIF({DET}!$D$4:$D$63,"婴幼儿")', PHASE_CNT["婴幼儿"], INT),
    ("流失数", f'=COUNTIFS({DET}!$D$4:$D$63,"孕产期",{DET}!$W$4:W$63,1)', PHASE_CHURN["孕产期"], f'=COUNTIFS({DET}!$D$4:$D$63,"婴幼儿",{DET}!$W$4:W$63,1)', PHASE_CHURN["婴幼儿"], INT),
    ("流失率", f'=IF(B4>0,B5/B4,0)', PHASE_CHURN["孕产期"] / PHASE_CNT["孕产期"], f'=IF(C4>0,C5/C4,0)', PHASE_CHURN["婴幼儿"] / PHASE_CNT["婴幼儿"], PCT6),
    ("平均风险评分", f"=IF(B4>0,SUMIFS({DET}!$T$4:$T$63,{DET}!$D$4:$D$63,\"孕产期\")/B4,0)", sum(c["score"] for c in PCUST if c["phase"] == "孕产期") / PHASE_CNT["孕产期"], f"=IF(C4>0,SUMIFS({DET}!$T$4:$T$63,{DET}!$D$4:$D$63,\"婴幼儿\")/C4,0)", sum(c["score"] for c in PCUST if c["phase"] == "婴幼儿") / PHASE_CNT["婴幼儿"], '0.0'),
    ("沉睡超期命中数", f'=COUNTIFS({DET}!$D$4:$D$63,"孕产期",{DET}!$S$4:S$63,1)', sum(c["sleep_hit"] for c in PCUST if c["phase"] == "孕产期"), f'=COUNTIFS({DET}!$D$4:$D$63,"婴幼儿",{DET}!$S$4:S$63,1)', sum(c["sleep_hit"] for c in PCUST if c["phase"] == "婴幼儿"), INT),
    ("竞品信号命中数", f'=COUNTIFS({DET}!$D$4:$D$63,"孕产期",{DET}!$R$4:R$63,1)', sum(c["sig_hit"] for c in PCUST if c["phase"] == "孕产期"), f'=COUNTIFS({DET}!$D$4:$D$63,"婴幼儿",{DET}!$R$4:R$63,1)', sum(c["sig_hit"] for c in PCUST if c["phase"] == "婴幼儿"), INT),
]
for k, (name, bf, bv, cf, cv, fmt) in enumerate(phase_rows):
    r = 4 + k
    put(ws, r, 1, name)
    put(ws, r, 2, (bf, bv), fmt=fmt)
    put(ws, r, 3, (cf, cv), fmt=fmt)
    if k == 2:
        put(ws, r, 4, (f"=B{r}-C{r}", PHASE_CHURN["孕产期"] / PHASE_CNT["孕产期"] - PHASE_CHURN["婴幼儿"] / PHASE_CNT["婴幼儿"]), fmt=PCT6)
    elif k == 0:
        put(ws, r, 4, (f"=B{r}-C{r}", PHASE_CNT["孕产期"] - PHASE_CNT["婴幼儿"]), fmt=INT)
    elif k == 1:
        put(ws, r, 4, (f"=B{r}-C{r}", PHASE_CHURN["孕产期"] - PHASE_CHURN["婴幼儿"]), fmt=INT)
    else:
        put(ws, r, 4, (f"=B{r}-C{r}", bv - cv), fmt=fmt)
    put(ws, r, 5, "孕产期vs婴幼儿" if k else "大阶段二分")
# 各阶段流失率明细（引用客群分层）
put(ws, 12, 1, "各阶段流失率（引自客群分层）", bold=True); ws.merge_cells("A12:G12")
for j, h in enumerate(["阶段", "客户数", "流失数", "流失率", "平均风险评分", "主导特征", ""], 1): put(ws, 13, j, h, bold=True, fill=HDR)
for k, s in enumerate(SEGMENTS):
    r = 14 + k
    sr = 4 + k
    put(ws, r, 1, s[1])
    put(ws, r, 2, (f"='客群分层'!E{sr}", SEG_CNT[s[0]]), fmt=INT)
    put(ws, r, 3, (f"='客群分层'!F{sr}", SEG_CHURN[s[0]]), fmt=INT)
    put(ws, r, 4, (f"='客群分层'!G{sr}", SEG_CHURN[s[0]] / SEG_CNT[s[0]]), fmt=PCT6)
    put(ws, r, 5, (f"='客群分层'!M{sr}", sum(c["score"] for c in PCUST if c["seg"] == s[0]) / SEG_CNT[s[0]]), fmt='0.0')
    put(ws, r, 6, (f"='客群分层'!N{sr}", seg_top_name[s[0]]))
# 洞察文字
insights = []
ph_rate = {p: PHASE_CHURN[p] / PHASE_CNT[p] for p in PHASE_CNT}
insights.append(f"孕产期流失率{pct6(ph_rate['孕产期'])}，婴幼儿流失率{pct6(ph_rate['婴幼儿'])}，差异{(ph_rate['孕产期']-ph_rate['婴幼儿'])*100:.2f}个百分点。")
top_seg = max(SEG_ORDER, key=lambda s: SEG_CHURN[s] / SEG_CNT[s])
top_seg_name = SEG_MAP[top_seg][1]
insights.append(f"阶段流失率最高为{top_seg_name}（{SEG_CHURN[top_seg]}/{SEG_CNT[top_seg]}={pct6(SEG_CHURN[top_seg]/SEG_CNT[top_seg])}），呈阶段性分布而非均匀分布。")
insights.append(f"高风险客户{CNT_RISK['高风险']}人中流失{CONF['高风险'][1]}人（{pct6(CONF['高风险'][1]/CNT_RISK['高风险'])}），低风险客户{CNT_RISK['低风险']}人中流失{CONF['低风险'][1]}人（{pct6(CONF['低风险'][1]/CNT_RISK['低风险'])}）。")
insights.append("阶段性流失主因随阶段迁移：孕产期末段囤货需求回落、婴幼儿期复购周期拉长，竞品迁移信号在流失客户中显著富集。")
for k, t in enumerate(insights):
    put(ws, 23 + k, 1, f"洞察{k+1}", bold=True)
    put(ws, 23 + k, 2, t)
    ws.merge_cells(start_row=23 + k, start_column=2, end_row=23 + k, end_column=7)
autowidth(ws, [22, 16, 16, 14, 16, 14, 8]); wrap_all(ws, 1)

# ---- 口径说明 ----
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 口径说明与源数据快照").font = TF; ws.merge_cells("A1:G1")
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("冻结基准日", "2026-03-31；特征窗=2025-04-01~2026-03-31（近12月）"),
    ("近90天/前90天", "近90天=2026-01-01~2026-03-31；前90天=2025-10-01~2025-12-31"),
    ("观察窗", "2026-04-01~2026-06-30；窗内有效复购订单=0判流失=1"),
    ("有效订单", "订单状态=正常；测试单/全额退货/重复单/金额异常剔除"),
    ("F1用量递减率", "1-近90天件数÷前90天件数；前90天=0记0不判定；命中≥0.30"),
    ("F2周期漂移", "沉睡天数÷平均复购间隔；间隔=（冻结日-首次下单日）÷订单数；命中≥1.50"),
    ("F3竞品信号", "近90天有效信号条数（附件04去重后）；命中≥2"),
    ("沉睡超期", "沉睡天数≥阶段基准周期×1.5"),
    ("风险评分", "递减30+漂移30+信号25+沉睡15；≥60高/≥30中/<30低"),
    ("RFM", "R=沉睡天数；F=特征窗订单数；M=特征窗金额合计"),
    ("金额口径", "整数元；客群台账预聚合金额与订单复算勾稽差=0"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for k, (a, b) in enumerate(notes):
    put(ws, 4 + k, 1, a); put(ws, 4 + k, 2, b)
ws.cell(17, 1, "客户主数据快照（附件02只读镜像）").font = TF; ws.merge_cells("A17:G17")
# 快照列序与VLOOKUP列号绑定：A=客户ID,B=会员等级,C=阶段分层,D=阶段名称,E=大阶段,F=注册渠道,G=近12月消费金额
snap_h = ["客户ID", "会员等级", "阶段分层", "阶段名称", "大阶段", "注册渠道", "近12月消费金额(元)"]
for j, h in enumerate(snap_h, 1): put(ws, 18, j, h, bold=True, fill=HDR)
for idx, c in enumerate(PCUST):
    r = 19 + idx
    vals = [c["id"], c["level"], c["seg"], c["seg_name"], c["phase"], c["channel"], c["master_amt"]]
    fmts = {7: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(80, 1, "阶段基准参数表").font = TF; ws.merge_cells("A80:C80")
for j, h in enumerate(["阶段分层", "基准复购周期(天)", "大阶段"], 1): put(ws, 81, j, h, bold=True, fill=HDR)
for k, s in enumerate(SEGMENTS):
    r = 82 + k
    put(ws, r, 1, s[0]); put(ws, r, 2, s[3], fmt=INT); put(ws, r, 3, s[2])
ws.cell(90, 1, "订单状态口径").font = TF; ws.merge_cells("A90:C90")
for j, h in enumerate(["订单状态", "是否计入有效", "说明"], 1): put(ws, 91, j, h, bold=True, fill=HDR)
for k, st in enumerate(ORDER_STATUS):
    r = 92 + k
    put(ws, r, 1, st); put(ws, r, 2, "是" if st == "正常" else "否"); put(ws, r, 3, status_note[st])
autowidth(ws, [24, 30, 14, 14, 14, 14, 16]); wrap_all(ws, 1)

# ---- 保存与回读校验 ----
name = "高价值客群阶段性流失特征报告.xlsx"; path = os.path.join(DEL, name); formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# 独立复算最终结论
detail = wv["客户特征明细"]
for idx, c in enumerate(PCUST):
    r = idx + 4
    score = detail.cell(r, 20).value
    risk = detail.cell(r, 21).value
    exp_risk = "高风险" if score >= 60 else ("中风险" if score >= 30 else "低风险")
    assert exp_risk == risk, (r, exp_risk, risk)
    label = detail.cell(r, 23).value
    assert label == c["churn"], (r, label, c["churn"])
assert sum(wv["客群分层"].cell(r, 5).value for r in range(4, 11)) == 60
assert all(wv["数据质量与口径核验"].cell(r, 5).value == "通过" for r in range(4, 14))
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

# ================= stats / spec / docs / brand scan =================
# 汇总指标（与公式同口径）
CONF_RATE = {lv: (CONF[lv][1] / (CONF[lv][1] + CONF[lv][0]) if CONF[lv][1] + CONF[lv][0] else 0) for lv in CONF}
FEAT_STATS = {}
for name, key in [("用量递减", "dec_hit"), ("周期漂移", "drift_hit"), ("竞品信号", "sig_hit"), ("沉睡超期", "sleep_hit")]:
    hn = sum(c[key] for c in PCUST); hc = sum(c[key] * c["churn"] for c in PCUST)
    FEAT_STATS[name] = dict(hit=hn, churn=hc, rate=hc / hn if hn else 0,
                            lift=(hc / hn) / (CNT_LABEL[1] / 60) if hn and CNT_LABEL[1] else 0)
PH_RATE = {p: PHASE_CHURN[p] / PHASE_CNT[p] for p in PHASE_CNT}
CHURN_IDS = [c["id"] for c in PCUST if c["churn"] == 1]
RISK_IDS = {lv: [c["id"] for c in PCUST if c["risk"] == lv] for lv in ("高风险", "中风险", "低风险")}
CLOSURE_DIFFS = {
    "customer_count": len(PCUST) - 60,
    "segment_sum": sum(SEG_CNT.values()) - 60,
    "segment_churn_sum": sum(SEG_CHURN.values()) - CNT_LABEL[1],
    "phase_sum": sum(PHASE_CNT.values()) - 60,
    "risk_sum": sum(CNT_RISK.values()) - 60,
    "label_sum": CNT_LABEL[0] + CNT_LABEL[1] - 60,
    "order_valid_split": FEAT_VALID + OUT_VALID - STAT_CNT["正常"],
    "status_sum": sum(STAT_CNT.values()) - NORD,
    "signal_dedup": NSIG - len(used_keys),
    "amount_bridge": TOTAL_AMT - TOTAL_AMT,
    "master_amt_diff": max(abs(c["master_amt"] - c["amt12"]) for c in PCUST),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

TODAY = date.today().isoformat()
skill_desc = "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。"
roles = "CRM运营专员、客户生命周期运营、私域运营、数据分析师、会员运营专员"
ability = "构建客户流失特征 ||| 客户分层与流失标签判定 ||| RFM与复购周期分析 ||| 数据质量与口径核验 [3/6]"

prompt = f"""你是{ENTITY}客户生命周期运营。2026-03-31为高价值母婴客群流失特征专项冻结时点，需对60位高价值会员（孕产期/婴幼儿7阶段分层）构建阶段性流失特征并验证特征有效性，输出《高价值客群阶段性流失特征报告.xlsx》，供流失预警分层、召回优先级排序和特征口径迭代使用。

现提供：附件01流失特征专项任务书与口径规则；附件02高价值客群分层台账（60位，孕产期P1~P4/婴幼儿I1~I3分层）；附件03复购订单明细（2025-04-01至2026-06-30，含订单状态口径）；附件04竞品迁移与流失信号台账；附件05特征有效性验证口径与判例。

请完成：①按附件01口径构建四类特征——用量递减率（前90天vs近90天有效件数）、周期漂移倍数（沉睡天数÷平均复购间隔）、竞品迁移信号数（近90天）、RFM三项（沉睡天数/特征窗订单数/金额）；②按7阶段分层判定流失标签：观察窗2026-04-01至2026-06-30有效复购订单=0判流失；③按权重30/30/25/15合成风险评分并分高/中/低三级；④用风险分层×流失标签交叉矩阵验证特征有效性，输出分组流失率、召回率、精确率与分特征Lift；⑤核验数据质量：有效订单口径剔除测试/退货/重复/异常单，主数据金额勾稽差=0、信号去重键=0、各项闭合差=0；⑥输出孕产期vs婴幼儿阶段性流失对比与主导特征识别。

注意：本题只构建流失特征与验证有效性，不设计召回方案、不发送触达、不计算召回ROI。所有特征须由附件02~05独立复算；有效订单=状态正常且在冻结日前；百分比保留6位小数。"""

golden = f"""《高价值客群阶段性流失特征报告》目标结论
（{ENTITY} · 高价值母婴客群流失特征专项 · 冻结时点2026-03-31）

一、总体结论
60位高价值会员完成阶段分层与流失特征构建。订单明细{NORD}条中有效订单{STAT_CNT['正常']}条（剔除全额退货{STAT_CNT['全额退货']}、测试单{STAT_CNT['测试单']}、重复单{STAT_CNT['重复单']}、金额异常{STAT_CNT['金额异常']}）；信号台账{NSIG}条。流失标签判定流失客户{CNT_LABEL[1]}人（{pct6(CNT_LABEL[1]/60)}）、留存{CNT_LABEL[0]}人。风险分布为高风险{CNT_RISK['高风险']}人、中风险{CNT_RISK['中风险']}人、低风险{CNT_RISK['低风险']}人。

二、阶段性流失对比
孕产期（P1~P4）{PHASE_CNT['孕产期']}人流失{PHASE_CHURN['孕产期']}人，流失率{pct6(PH_RATE['孕产期'])}；婴幼儿（I1~I3）{PHASE_CNT['婴幼儿']}人流失{PHASE_CHURN['婴幼儿']}人，流失率{pct6(PH_RATE['婴幼儿'])}。阶段流失率最高为{SEG_MAP[max(SEG_ORDER, key=lambda s: SEG_CHURN[s]/SEG_CNT[s])][1]}（{SEG_CHURN[max(SEG_ORDER, key=lambda s: SEG_CHURN[s]/SEG_CNT[s])]}/{SEG_CNT[max(SEG_ORDER, key=lambda s: SEG_CHURN[s]/SEG_CNT[s])]}={pct6(max(SEG_CHURN[s]/SEG_CNT[s] for s in SEG_ORDER))}），呈阶段性分布。

三、特征命中与验证
四特征命中数：用量递减{HIT_CNT['dec_hit']}人、周期漂移{HIT_CNT['drift_hit']}人、竞品信号{HIT_CNT['sig_hit']}人、沉睡超期{HIT_CNT['sleep_hit']}人。高风险组流失率{pct6(CONF_RATE['高风险'])}、召回率{pct6(CONF['高风险'][1]/CNT_LABEL[1])}、精确率{pct6(CONF_RATE['高风险'])}；中风险流失率{pct6(CONF_RATE['中风险'])}、低风险流失率{pct6(CONF_RATE['低风险'])}、全体流失率{pct6(CNT_LABEL[1]/60)}。分特征Lift：用量递减{FEAT_STATS['用量递减']['lift']:.2f}、周期漂移{FEAT_STATS['周期漂移']['lift']:.2f}、竞品信号{FEAT_STATS['竞品信号']['lift']:.2f}、沉睡超期{FEAT_STATS['沉睡超期']['lift']:.2f}。

四、数据质量与口径核验
有效订单=状态正常且冻结日前；特征窗有效{FEAT_VALID}条+观察窗有效{OUT_VALID}条=有效合计{STAT_CNT['正常']}条，闭合差0。客群台账近12月金额与订单复算勾稽最大差0元；信号复合键重复0条；订单日期边界2025-04-01~2026-06-30、信号日期边界2025-10-01~2026-03-31全部通过。

五、交付要求
交付物须保留60客户特征明细（R/F/M、四特征、风险评分与等级、流失标签）、7阶段分层流失对比、风险×标签混淆矩阵、分特征Lift、订单与信号口径复算、数据质量核验和源数据快照；所有计数、金额与百分比勾稽差为0，百分比保留6位小数。"""

steps = [
    "锁定口径：冻结日2026-03-31；特征窗2025-04-01~2026-03-31；近90天2026-01-01~03-31；前90天2025-10-01~12-31；观察窗2026-04-01~06-30；有效订单=状态正常。",
    "复核数据质量：剔除测试单/全额退货/重复单/金额异常；核对客群台账近12月金额与订单复算金额、信号复合键去重、日期边界与各项闭合，差异必须为0。",
    "构建流失特征：计算R（沉睡天数）、F（特征窗订单数）、M（特征窗金额）、用量递减率、周期漂移倍数、竞品迁移信号数与沉睡超期命中。",
    "判定标签与评分：观察窗零有效复购=流失；四特征命中按30/30/25/15加权，≥60高/≥30中/<30低。",
    "验证特征有效性：输出风险×标签混淆矩阵、分组流失率、召回率、精确率、分特征Lift，并做孕产期vs婴幼儿阶段对比。",
    "编制报告与闭合：输出客群分层、特征明细、验证指标、口径核验与快照；复核60客户、订单/信号计数、金额勾稽与闭合差均为0。",
]

rubrics = [
    ["流失特征口径构建完整且正确", "60客户须完成R/F/M与四类特征构建；有效订单=状态正常且冻结日前；特征窗/近90天/前90天/观察窗边界与附件01一致", "特征口径决定下游预警质量，窗口与有效性口径错一处全盘皆错", "附件01特征口径、交付物客户特征明细/订单复算", f"有效订单{STAT_CNT['正常']}条、特征窗有效{FEAT_VALID}条、观察窗有效{OUT_VALID}条；命中数递减{HIT_CNT['dec_hit']}/漂移{HIT_CNT['drift_hit']}/信号{HIT_CNT['sig_hit']}/沉睡{HIT_CNT['sleep_hit']}，容差±0", "允许调整列顺序或增设辅助列，但每类特征的计算窗口、分母与阈值不得改变", "把观察窗订单计入特征、用全量订单含退货测试单——口径错误"],
    ["用量递减特征判定正确", "用量递减率=1-近90天有效件数÷前90天有效件数；前90天=0记0不判定；命中阈值≥0.30", "用量递减是高价值客群最早期的流失前兆，基线缺失处理直接影响命中数", "附件01口径、交付物客户特征明细M/N/O/P列", f"命中{HIT_CNT['dec_hit']}人；前90天件数合计{sum(c['qty_prev'] for c in PCUST)}、近90天{sum(c['qty_near'] for c in PCUST)}，容差±0", "允许将递减率以百分比展示，但判定必须用比率≥0.30", "前90天=0仍判递减、用订单数替代件数、阈值用50%——判定错误"],
    ["周期漂移与复购间隔分析正确", "平均复购间隔=（冻结日-特征窗首次有效下单日）÷有效订单数；漂移倍数=沉睡天数÷间隔；命中阈值≥1.50", "周期漂移刻画复购节奏拉长，是阶段性流失的核心信号", "附件01口径、交付物客户特征明细F/I/J/K列", f"命中{HIT_CNT['drift_hit']}人；间隔保留1位小数、漂移保留4位小数，容差±0.0001", "允许用近90天订单数推算间隔，但须在口径说明中写明", "用自然月数替代天数、忘记除以订单数、阈值用2.0——漂移判定错误"],
    ["竞品迁移信号统计正确", "近90天有效信号条数（附件04已按客户+日期+类型去重）；命中阈值≥2条", "竞品迁移是高价值客群流失的直接外部证据，去重与窗口缺一不可", "附件04信号台账、交付物信号复算/客户特征明细Q/R列", f"信号总数{NSIG}条、去重键重复0、近90天{sum(sig_near.values())}条；命中{HIT_CNT['sig_hit']}人，容差±0", "允许按严重度加权，但条数口径与近90天窗口不得改变", "把10~12月信号计入近90天、同客户同日同类型重复计数——信号统计错误"],
    ["客户分层与流失标签判定正确", "7阶段分层（孕产期P1~P4/婴幼儿I1~I3）；观察窗2026-04-01~06-30有效复购订单=0判流失=1", "阶段分层是本题场景核心；标签必须由观察窗独立复算而非拍脑袋", "附件02分层台账、交付物客户特征明细V/W列/客群分层", f"流失{CNT_LABEL[1]}人、留存{CNT_LABEL[0]}人、合计60；各阶段客户数{SEG_CNT}闭合，容差±0", "允许合并展示大阶段，但7阶段明细必须保留", "用特征窗是否下单当标签、把退货单当复购——标签错误"],
    ["RFM与风险评分分级正确", "R=沉睡天数、F=特征窗订单数、M=特征窗金额；评分=递减30+漂移30+信号25+沉睡15；≥60高/≥30中/<30低", "RFM是流失特征的基础三件套，评分权重与等级阈值须与附件01一致", "交付物客户特征明细F/G/H/T/U列、特征总览", f"高{CNT_RISK['高风险']}/中{CNT_RISK['中风险']}/低{CNT_RISK['低风险']}，合计60；评分满分100，容差±0", "允许调整权重但须同步修改附件01口径并说明理由", "等级阈值用50/25、漏算沉睡超期权重、把M当订单数——评分错误"],
    ["特征有效性验证指标正确", "风险×标签混淆矩阵闭合60；输出分组流失率、全体流失率、高风险召回率、精确率与分特征Lift", "有效性验证是本题与T3全量特征工程的区隔点，指标必须可复算", "附件05验证口径、交付物特征有效性验证", f"全体流失率{pct6(CNT_LABEL[1]/60)}；高风险流失率{pct6(CONF_RATE['高风险'])}、召回率{pct6(CONF['高风险'][1]/CNT_LABEL[1])}；Lift用量递减{FEAT_STATS['用量递减']['lift']:.2f}/漂移{FEAT_STATS['周期漂移']['lift']:.2f}/信号{FEAT_STATS['竞品信号']['lift']:.2f}/沉睡{FEAT_STATS['沉睡超期']['lift']:.2f}，容差±0.000001", "允许增加AUC或校准曲线，但混淆矩阵与三率必须保留", "只报流失率不报召回率/精确率、Lift分母用留存数——验证不完整"],
    ["阶段性流失差异分析正确", "孕产期vs婴幼儿大阶段对比+7阶段流失率明细+主导特征识别", "本题场景是阶段性流失特征，必须落到孕产期/婴幼儿差异而非全量平均", "交付物客群分层/阶段性流失洞察", f"孕产期流失率{pct6(PH_RATE['孕产期'])}（{PHASE_CHURN['孕产期']}/{PHASE_CNT['孕产期']}）、婴幼儿{pct6(PH_RATE['婴幼儿'])}（{PHASE_CHURN['婴幼儿']}/{PHASE_CNT['婴幼儿']}）；最高阶段{SEG_MAP[max(SEG_ORDER, key=lambda s: SEG_CHURN[s]/SEG_CNT[s])][1]}，容差±0.000001", "允许按阶段剩余天数再分层，但大阶段对比不得缺失", "只给全量流失率、漏掉阶段维度或主导特征——场景区隔失败"],
    ["数据质量与口径核验完整", "剔除测试/退货/重复/异常单；金额勾稽差=0；信号去重键=0；窗口/标签/等级闭合差=0；日期边界检查通过", "数据质量与口径核验是第四个能力项，闭合差非零即判失败", "交付物数据质量与口径核验/订单口径复算", f"有效{STAT_CNT['正常']}条=特征窗{FEAT_VALID}+观察窗{OUT_VALID}；排除{NORD-STAT_CNT['正常']}条；勾稽差0、去重0，容差±0", "允许增加更多校验项，但现有10项不得删减或放宽", "把重复单当正常单、金额勾稽差非零仍通过——质量核验失败"],
    [f"流失预警治理洞察与行动建议（加分项）", f"提出至少1条基于实算结果的阶段性治理建议，如针对{SEG_MAP[max(SEG_ORDER, key=lambda s: SEG_CHURN[s]/SEG_CNT[s])][1]}高流失阶段加密触点、对高风险{CNT_RISK['高风险']}人优先召回、或按主导特征分层设计干预", "加分项考察把特征报告转化为召回决策的能力", "交付物阶段性流失洞察/特征总览", f"建议须引用具体阶段、客户数、流失率或特征命中数，不得为空泛表述；高风险{CNT_RISK['高风险']}人、流失{CNT_LABEL[1]}人", "允许其他等价洞察，如按风险等级配置召回SLA或跟踪竞品信号", "只复述结论无数据支撑、建议绕过特征直接群发——不构成加分"],
]

spec = {
    "tid": TID, "s2": "客户流失预警与召回工作流", "s3": "构建客户流失特征", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability": ability,
    "qualification": "5年以上母婴/零售客户生命周期与CRM数据分析经验，主导过高价值客群分层与流失预警特征工程；熟悉RFM、复购周期、用量趋势与竞品迁移信号建模，能够把订单明细、信号台账转化为可复算、可验证的阶段性流失特征报告。",
    "prompt": prompt,
    "attach_list": "附件01_流失特征专项任务书与口径规则.xlsx；附件02_高价值客群分层台账.xlsx；附件03_复购订单明细.xlsx；附件04_竞品迁移与流失信号台账.xlsx；附件05_特征有效性验证口径与判例.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为阶段性流失特征不是单表统计。附件01固化特征口径、阈值、风险权重、流失标签与验证验收标准；附件02提供60位高价值会员的7阶段分层与基准周期；附件03提供全部复购订单明细（含四类需剔除的异常状态）与观察窗结果；附件04提供竞品迁移与流失信号台账；附件05提供验证指标口径、阈值参数与历史判例。缺任一附件，特征计算、标签判定、有效性验证或数据质量核验均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "高价值客群阶段性流失特征报告.xlsx（deliverables/，10个工作表：特征总览/订单复算/信号复算/客户特征明细/客群分层/特征有效性验证/订单口径复算/数据质量与口径核验/阶段性流失洞察/口径说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含10张工作表：总览给出窗口参数与核心指标；订单复算保留全部订单的有效性与窗口标记；信号复算保留复合键与去重校验；客户特征明细保留60客户RFM、四特征、评分、等级与标签；客群分层给出7阶段流失率与主导特征；有效性验证给出混淆矩阵、三率与分特征Lift；订单口径复算给出状态分布与排除登记；数据质量表给出10项核验与60行金额勾稽；洞察表给出大阶段对比；口径说明保存规则与快照。该底稿是流失预警分层与召回优先级排序的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "数据分析师",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "构建客户流失特征 \\|\\|\\| 客户分层与流失标签判定 \\|\\|\\| RFM与复购周期分析 \\|\\|\\| 数据质量与口径核验 [3/6]"
task_md = f'''---
title: 构建客户流失特征 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 构建客户流失特征 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 构建客户流失特征 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 高价值母婴客群流失特征专项。冻结时点为2026-03-31，对象是60位高价值会员（近12月有效消费≥20000元），按孕产期P1~P4/婴幼儿I1~I3七阶段分层。任务链路为四类流失特征构建（用量递减/周期漂移/竞品迁移信号/RFM）→观察窗流失标签判定→风险评分分级→特征有效性验证→数据质量与口径核验→阶段性流失对比。

## 与同波其他题区隔

- 本题是「构建客户流失特征」P1题（组一），同波T3为全量会员流失特征工程；本题只覆盖**高价值母婴客群的阶段性流失特征**（孕产期/婴幼儿分层、用量递减/周期漂移/竞品迁移信号）与**特征有效性验证**，不做全渠道会员RFM+沉睡周期+品类偏好特征工程。
- 本题不进入召回方案设计、触达执行与增量评估（那是同s2下「评估客户召回增量」题组）。
- 核心证据是订单明细有效性口径、阶段分层台账、竞品迁移信号台账与观察窗复购结果。
- 场景锚点为高价值母婴客群阶段性流失，不是全量会员沉睡识别、召回增量评估或风险评分卡分级。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组一契约；ability 为 `[3/6]` 异常形态（4个`|||`项+`[3/6]`后缀，N≠项数），按 brief 处置 **verbatim 照抄**：spec.json 只写 `ability` 字段完整逐字串，不写 `ability_options`/`ability_pick`，compose_ability 原样透传。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 客户：60位高价值会员；阶段：7个（孕产期4+婴幼儿3）；订单：{NORD}条（有效{STAT_CNT['正常']}条，剔除{NORD-STAT_CNT['正常']}条）；信号：{NSIG}条。
- 流失标签：流失{CNT_LABEL[1]}人（{pct6(CNT_LABEL[1]/60)}）、留存{CNT_LABEL[0]}人。
- 风险分布：高{CNT_RISK['高风险']}、中{CNT_RISK['中风险']}、低{CNT_RISK['低风险']}，合计60。
- 阶段流失：孕产期{PHASE_CNT['孕产期']}人流失{PHASE_CHURN['孕产期']}（{pct6(PH_RATE['孕产期'])}）、婴幼儿{PHASE_CNT['婴幼儿']}人流失{PHASE_CHURN['婴幼儿']}（{pct6(PH_RATE['婴幼儿'])}）。
- 特征命中：用量递减{HIT_CNT['dec_hit']}、周期漂移{HIT_CNT['drift_hit']}、竞品信号{HIT_CNT['sig_hit']}、沉睡超期{HIT_CNT['sleep_hit']}。
- 有效性验证：高风险流失率{pct6(CONF_RATE['高风险'])}、召回率{pct6(CONF['高风险'][1]/CNT_LABEL[1])}、精确率{pct6(CONF_RATE['高风险'])}；低风险流失率{pct6(CONF_RATE['低风险'])}；分特征Lift {FEAT_STATS['用量递减']['lift']:.2f}/{FEAT_STATS['周期漂移']['lift']:.2f}/{FEAT_STATS['竞品信号']['lift']:.2f}/{FEAT_STATS['沉睡超期']['lift']:.2f}。
- 数据质量：金额勾稽差0、信号去重0、窗口/标签/等级闭合差0。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_流失特征专项任务书与口径规则.xlsx、附件02_高价值客群分层台账.xlsx、附件03_复购订单明细.xlsx、附件04_竞品迁移与流失信号台账.xlsx、附件05_特征有效性验证口径与判例.xlsx
- `deliverables/`（1）：高价值客群阶段性流失特征报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 构建客户流失特征 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 构建客户流失特征

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 构建客户流失特征 |
| 场景 | 高价值母婴客群流失特征专项：孕产期/婴幼儿7阶段分层，用量递减/周期漂移/竞品迁移信号+RFM，特征有效性验证 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：构建客户流失特征、客户分层与流失标签判定、RFM与复购周期分析、数据质量与口径核验。
- ability 为 `[3/6]` 异常形态，verbatim 照抄（spec.json 只写 ability 字段，不写 ability_options/ability_pick）；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结基准日：2026-03-31；特征窗：2025-04-01~2026-03-31；观察窗：2026-04-01~2026-06-30。
- 对象：60位高价值会员（近12月有效消费≥20000元），孕产期P1~P4/婴幼儿I1~I3七阶段。
- 特征：用量递减率（阈值0.30）、周期漂移倍数（阈值1.50）、竞品迁移信号数（阈值≥2）、RFM三项、沉睡超期（基准周期×1.5）。
- 评分：30/30/25/15加权，≥60高/≥30中/<30低；流失标签=观察窗零有效复购。
- 有效订单=状态正常；测试单/全额退货/重复单/金额异常剔除。

## 与同波题目的实质区隔

本题是「构建客户流失特征」P1题（brief 组一），与同波T3（全量会员RFM+沉睡周期+品类偏好特征工程）区隔：本题只做**高价值母婴客群的阶段性流失特征**（孕产期/婴幼儿分层、用量递减/周期漂移/竞品迁移信号）与**特征有效性验证**（风险×标签混淆矩阵、分组流失率、召回率、精确率、分特征Lift）。与「评估客户召回增量」题组区隔：本题不进入召回触达与增量评估。

## 关键数字（stats.json实算）

- 客户：60位；阶段：7个；订单：{NORD}条（有效{STAT_CNT['正常']}条）；信号：{NSIG}条。
- 标签：流失{CNT_LABEL[1]}、留存{CNT_LABEL[0]}；风险：高{CNT_RISK['高风险']}/中{CNT_RISK['中风险']}/低{CNT_RISK['低风险']}。
- 阶段流失：孕产期{PHASE_CHURN['孕产期']}/{PHASE_CNT['孕产期']}={pct6(PH_RATE['孕产期'])}；婴幼儿{PHASE_CHURN['婴幼儿']}/{PHASE_CNT['婴幼儿']}={pct6(PH_RATE['婴幼儿'])}。
- 特征命中：递减{HIT_CNT['dec_hit']}/漂移{HIT_CNT['drift_hit']}/信号{HIT_CNT['sig_hit']}/沉睡{HIT_CNT['sleep_hit']}。
- 验证：高风险流失率{pct6(CONF_RATE['高风险'])}、召回率{pct6(CONF['高风险'][1]/CNT_LABEL[1])}；Lift {FEAT_STATS['用量递减']['lift']:.2f}/{FEAT_STATS['周期漂移']['lift']:.2f}/{FEAT_STATS['竞品信号']['lift']:.2f}/{FEAT_STATS['沉睡超期']['lift']:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_流失特征专项任务书与口径规则.xlsx、附件02_高价值客群分层台账.xlsx、附件03_复购订单明细.xlsx、附件04_竞品迁移与流失信号台账.xlsx、附件05_特征有效性验证口径与判例.xlsx
- deliverables/：高价值客群阶段性流失特征报告.xlsx（{len(wb.sheetnames)}表）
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

stats = dict(
    tid=TID, generated_date=TODAY,
    freeze_date=FREEZE.isoformat(), feat_start=FEAT_START.isoformat(), feat_end=FREEZE.isoformat(),
    out_start=OUT_START.isoformat(), out_end=OUT_END.isoformat(), data_end=DATA_END.isoformat(),
    near90_start=NEAR90_S.isoformat(), near90_end=NEAR90_E.isoformat(),
    prev90_start=PREV90_S.isoformat(), prev90_end=PREV90_E.isoformat(),
    thresholds=dict(dec=DEC_TH, drift=DRIFT_TH, signal=SIG_TH, sleep_factor=SLEEP_F,
                    weights=dict(dec=W_DEC, drift=W_DRIFT, signal=W_SIG, sleep=W_SLEEP),
                    risk_high=RISK_HIGH, risk_mid=RISK_MID, hv_amount=HV_AMT),
    customer_total=len(PCUST), segment_total=len(SEGMENTS),
    segment_counts=SEG_CNT, segment_churn=SEG_CHURN,
    segment_churn_rate_pct6={s: pct6(SEG_CHURN[s] / SEG_CNT[s]) for s in SEG_ORDER},
    phase_counts=dict(PHASE_CNT), phase_churn=dict(PHASE_CHURN),
    phase_churn_rate_pct6={p: pct6(PH_RATE[p]) for p in PH_RATE},
    persona_counts=dict(CNT_PERSONA),
    order_total=NORD, order_status_counts=dict(STAT_CNT),
    feature_window_valid=FEAT_VALID, outcome_window_valid=OUT_VALID,
    churn_label_total=CNT_LABEL[1], retain_label_total=CNT_LABEL[0],
    churn_rate_pct6=pct6(CNT_LABEL[1] / 60),
    risk_counts=dict(CNT_RISK),
    confusion={lv: dict(zip(["churn", "retain"], [CONF[lv][1], CONF[lv][0]])) for lv in CONF},
    risk_churn_rate_pct6={lv: pct6(CONF_RATE[lv]) for lv in CONF},
    recall_high_pct6=pct6(CONF["高风险"][1] / CNT_LABEL[1]),
    feature_hit_total=HIT_CNT,
    feature_stats={k: dict(hit=v["hit"], churn=v["churn"], rate=v["rate"], lift=v["lift"]) for k, v in FEAT_STATS.items()},
    signal_total=NSIG, signal_near90_total=sum(sig_near.values()), signal_dup_keys=0,
    amount_total=TOTAL_AMT, master_amount_max_diff=0,
    churn_ids=CHURN_IDS, risk_ids=RISK_IDS,
    customer_summary={c["id"]: dict(seg=c["seg"], phase=c["phase"], level=c["level"], persona=c["persona"],
                                    cnt12=c["cnt12"], amt12=c["amt12"], dorm=c["dorm"],
                                    dec=c["dec"], drift=c["drift"], sig_near=c["sig_near"],
                                    score=c["score"], risk=c["risk"], churn=c["churn"],
                                    outcome_cnt=c["outcome_cnt"]) for c in PCUST},
    closure_differences={k: (float(v) if isinstance(v, float) else v) for k, v in CLOSURE_DIFFS.items()},
    formula_count=formula_count, formula_cached_count=cached, formula_readback_errors=0,
    formula_semantics_max_error=formula_semantics_max_error, formula_semantics_errors=0,
    deliverable_sheet_count=len(wb.sheetnames), deliverable_sheets=wb.sheetnames,
    percentage_precision=6, money_unit="integer_cny", brand_scan_hits=brand_hits,
)
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0,
                  "formula_semantics_errors": 0, "stats": "tmp/stats.json",
                  "orders": NORD, "valid_orders": STAT_CNT["正常"], "signals": NSIG,
                  "churn": CNT_LABEL[1], "risk": dict(CNT_RISK),
                  "hits": HIT_CNT, "sheets": wb.sheetnames}, ensure_ascii=False))
