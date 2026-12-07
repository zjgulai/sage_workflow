#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037511327174454 识别订单履约延误（棉朵BloomBaby 大促峰值+跨境线路延误专项识别）。

场景：618/双11 峰值窗口与跨境小包线路的延误专项台账。
数据模型：6条线路×4个期间的订单履约台账；承诺送达日=下单日+线路标准时效；
延误天数=实际签收日-承诺送达日；节点增量滞留定位瓶颈节点→原因家族归因；
分级优先级 P0/P1/P2；异常单覆盖核查（在途/节点缺失/归因缺口）。
"""
import json, os, re, sys, zipfile, random, xml.etree.ElementTree as ET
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

TID = "7709037511327174454"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 5)          # 专项台账基准日：双11窗口已关闭、尾部订单仍在途
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))
def xserial(d): return float(to_excel(d))

# ---------- 期间（4个：常态A/618峰值/常态B/双11峰值） ----------
PERIODS = [
    ("常态期A", "常态", "2026-04-01", "2026-05-31"),
    ("618峰值期", "峰值", "2026-06-01", "2026-06-30"),
    ("常态期B", "常态", "2026-09-01", "2026-10-31"),
    ("双11峰值期", "峰值", "2026-11-01", "2026-11-30"),
]
PERIOD_DEFS = {p[0]: dict(group=p[1], start=dt(p[2]), end=dt(p[3])) for p in PERIODS}

# ---------- 线路（6条：3跨境小包+3国内干线） ----------
# code, name, linetype, promise_days(承诺时效), node plan offsets[O1..O5]
LINES = [
    ("L01", "跨境小包-美线",     "跨境", 12, [1, 6, 8, 11, 12]),
    ("L02", "跨境小包-欧线",     "跨境", 15, [1, 8, 11, 14, 15]),
    ("L03", "跨境小包-东南亚线", "跨境", 10, [1, 5, 7, 9, 10]),
    ("L04", "国内干线-华东线",   "国内",  3, [1, 2, 2,  3,  3]),
    ("L05", "国内干线-华南线",   "国内",  4, [1, 2, 3,  4,  4]),
    ("L06", "国内干线-西南线",   "国内",  5, [1, 3, 4,  5,  5]),
]
LINE_DEFS = {l[0]: dict(name=l[1], ltype=l[2], promise=l[3], offsets=l[4]) for l in LINES}
# 节点代码→节点名称（按线路类型）
NODE_NAMES = {
    "O1": "仓内出库",
    "O2": {"跨境": "国际干线", "国内": "国内干线"},
    "O3": {"跨境": "目的国清关", "国内": "分拨中心"},
    "O4": "末端派送",
    "O5": "签收确认",
}
NODE_CODES = ["O1", "O2", "O3", "O4", "O5"]
# 节点→原因家族（O3按线路类型分化）
NODE_FAMILY = {
    "O1": "仓配衔接延误",
    "O2": "干线拥堵延误",
    "O4": "末端派送延误",
    "O5": "末端派送延误",
}
FAMILIES = ["干线拥堵延误", "清关延误", "分拨积压延误", "仓配衔接延误", "末端派送延误"]

def family_of(node, ltype):
    if node == "O3":
        return "清关延误" if ltype == "跨境" else "分拨积压延误"
    return NODE_FAMILY[node]

# ---------- 渠道（按线路类型） ----------
CHANNELS = {"跨境": ["天猫国际", "独立站"], "国内": ["抖音", "天猫", "京东", "拼多多"]}
ORDER_TYPES = ["急单", "标品"]

# ---------- 分级优先级阈值 ----------
HV_AMOUNT = 600          # 高值单金额线（元）
P0_DELAY, P0_RUSH, P0_CB, P0_HV = 5, 3, 4, 3
P1_DELAY, P1_BONUS = 3, 2

def priority_of(delay_days, otype, ltype, amount):
    """互斥判定：P0→P1→P2；delay<=0 返回 '—'。"""
    if delay_days <= 0:
        return "—"
    hv = amount >= HV_AMOUNT
    if (delay_days >= P0_DELAY or (otype == "急单" and delay_days >= P0_RUSH)
            or (ltype == "跨境" and delay_days >= P0_CB) or (hv and delay_days >= P0_HV)):
        return "P0"
    if (delay_days >= P1_DELAY or (otype == "急单" and delay_days == P1_BONUS)
            or (ltype == "跨境" and delay_days == P1_BONUS) or (hv and delay_days == P1_BONUS)):
        return "P1"
    return "P2"

# ---------- 订单生成 ----------
# 每条线路×期间的订单数（台账全量口径，含在途）
CELL_COUNTS = {
    "L01": [5, 8, 5, 9],    # 美线   常态A/618/常态B/双11
    "L02": [4, 7, 4, 8],    # 欧线
    "L03": [4, 7, 4, 8],    # 东南亚线
    "L04": [10, 18, 10, 20],# 华东
    "L05": [8, 14, 8, 16],  # 华南
    "L06": [7, 12, 7, 14],  # 西南
}
# 延误概率：线路类型×期间分组
DELAY_PROB = {
    ("国内", "常态"): 0.12, ("国内", "峰值"): 0.30,
    ("跨境", "常态"): 0.18, ("跨境", "峰值"): 0.40,
}
EARLY_PROB = 0.10            # 提前签收概率（相对已签收）
PEAK_BONUS = 1               # 峰值期延误天数+1
# 瓶颈节点权重：线路类型×期间分组 → {节点:权重}
BOT_WEIGHTS = {
    ("国内", "常态"): {"O1": 0.10, "O2": 0.35, "O3": 0.30, "O4": 0.25},
    ("国内", "峰值"): {"O1": 0.10, "O2": 0.45, "O3": 0.15, "O4": 0.30},
    ("跨境", "常态"): {"O1": 0.10, "O2": 0.30, "O3": 0.30, "O4": 0.30},
    ("跨境", "峰值"): {"O1": 0.10, "O2": 0.45, "O3": 0.20, "O4": 0.25},
}
# 延误天数分布档位：[(天数区间, 权重)]，峰值再+PEAK_BONUS
DELAY_BANDS = [(1, 2, 0.62), (3, 4, 0.27), (5, 7, 0.09), (8, 12, 0.02)]

def pick_delay_days(rng, ltype, group):
    r = rng.random()
    acc = 0.0
    lo = hi = None
    for a, b, w in DELAY_BANDS:
        acc += w
        if r <= acc:
            lo, hi = a, b
            break
    d = rng.randint(lo, hi)
    if group == "峰值":
        d += PEAK_BONUS
    # 跨境线路天数上浮一档：10%概率再+1
    if ltype == "跨境" and rng.random() < 0.10:
        d += 1
    return d

def weighted_choice(rng, weights):
    r = rng.random(); acc = 0.0
    for k, w in weights.items():
        acc += w
        if r <= acc:
            return k
    return list(weights)[-1]

rng = random.Random(20261205)
ORDERS = []        # 全量订单（含在途）
NODE_ROWS = []     # 节点轨迹（仅已完成节点；gap订单无行）
oid_n = 0
# 跨境瓶颈轮转序列：干线40%/清关30%/末端30%/仓配10%
CB_BOT_CYCLE = ["O2", "O3", "O4", "O2", "O3", "O4", "O2", "O3", "O1", "O4"]
cb_bot = [0]

def new_oid(order_date):
    global oid_n
    oid_n += 1
    return f"SO{order_date.strftime('%Y%m%d')}{oid_n:04d}"

for li, (lcode, lname, ltype, promise, offsets) in enumerate(LINES):
    for pi, (pname, pgroup, ps, pe) in enumerate(PERIODS):
        pstart, pend = dt(ps), dt(pe)
        span = (pend - pstart).days + 1
        for k in range(CELL_COUNTS[lcode][pi]):
            odate = pstart + timedelta(days=rng.randrange(span))
            oid = new_oid(odate)
            channel = rng.choice(CHANNELS[ltype])
            otype = "急单" if rng.random() < 0.20 else "标品"
            if rng.random() < 0.18:
                amount = round(rng.uniform(600, 1200), 2)
            else:
                amount = round(rng.uniform(80, 599.99), 2)
            promise_date = odate + timedelta(days=promise)
            # 在途判定：预计签收（承诺+3天缓冲）晚于基准日前2天 → 仍在途
            is_transit = (promise_date + timedelta(days=3)) > (REPORT_DATE - timedelta(days=2))
            # 节点计划完成日
            plan_dates = [odate + timedelta(days=off) for off in offsets]
            order = dict(id=oid, channel=channel, lcode=lcode, lname=lname,
                         ltype=ltype, period=pname, pgroup=pgroup,
                         order_date=odate, otype=otype, amount=amount,
                         promise=promise, promise_date=promise_date,
                         sign_date=None, status="在途", delay_days=0,
                         bottleneck=None, node_data=True, idx=len(ORDERS))
            if is_transit:
                # 已完成节点：计划完成日 <= 基准日-1 的节点视为已完成（实际=计划）
                cutoff = REPORT_DATE - timedelta(days=1)
                for ni, nc in enumerate(NODE_CODES):
                    if plan_dates[ni] <= cutoff:
                        NODE_ROWS.append(dict(order=oid, node=nc,
                            nname=NODE_NAMES[nc] if nc in ("O1", "O4", "O5") else NODE_NAMES[nc][ltype],
                            plan=plan_dates[ni], actual=plan_dates[ni],
                            pplan=(odate if ni == 0 else plan_dates[ni - 1]),
                            pactual=(odate if ni == 0 else plan_dates[ni - 1])))
                ORDERS.append(order)
                continue
            # 已签收：判定 提前/正常/延误
            r = rng.random()
            cell_prob = DELAY_PROB[(ltype, pgroup)]
            delay_days, bottleneck = 0, None
            if r < EARLY_PROB:
                delay_days = -1
                bottleneck = "EARLY"
            elif r < EARLY_PROB + cell_prob:
                delay_days = pick_delay_days(rng, ltype, pgroup)
                if ltype == "跨境":
                    # 跨境瓶颈确定性轮转：保证干线/清关/末端三家族均有样本
                    bottleneck = CB_BOT_CYCLE[cb_bot[0] % len(CB_BOT_CYCLE)]
                    cb_bot[0] += 1
                else:
                    bottleneck = weighted_choice(rng, BOT_WEIGHTS[(ltype, pgroup)])
            order["delay_days"] = delay_days
            order["bottleneck"] = bottleneck
            # 实际签收日 = 承诺日 + delay_days（delay_days 为整天差）
            order["sign_date"] = promise_date + timedelta(days=delay_days)
            order["status"] = "已签收"
            # 节点实际完成日：瓶颈节点及其下游整体平移 delay_days；EARLY 在随机节点-1
            actuals = list(plan_dates)
            if bottleneck == "EARLY":
                eidx = rng.randrange(5)
                for ni in range(eidx, 5):
                    actuals[ni] = plan_dates[ni] - timedelta(days=1)
            elif bottleneck:
                bidx = NODE_CODES.index(bottleneck)
                for ni in range(bidx, 5):
                    actuals[ni] = plan_dates[ni] + timedelta(days=delay_days)
            for ni, nc in enumerate(NODE_CODES):
                NODE_ROWS.append(dict(order=oid, node=nc,
                    nname=(NODE_NAMES[nc] if nc in ("O1", "O4", "O5") else NODE_NAMES[nc][ltype]),
                    plan=plan_dates[ni], actual=actuals[ni],
                    pplan=(odate if ni == 0 else plan_dates[ni - 1]),
                    pactual=(odate if ni == 0 else actuals[ni - 1])))
            ORDERS.append(order)

# ---------- 覆盖缺口：节点上报缺失订单（签收但无节点轨迹） ----------
signed_orders = [o for o in ORDERS if o["status"] == "已签收"]
delayed_orders = [o for o in signed_orders if o["delay_days"] > 0]
# 确定性选取：2笔延误单+1笔正常单 → 节点上报缺失
_gap_idx = sorted({3 % len(delayed_orders), 17 % len(delayed_orders)})
gap_ids = {delayed_orders[i]["id"] for i in _gap_idx}
_non_delayed = [o for o in signed_orders if o["delay_days"] <= 0]
gap_ids.add(_non_delayed[5 % len(_non_delayed)]["id"])
assert len(gap_ids) == 3
for o in ORDERS:
    if o["id"] in gap_ids:
        o["node_data"] = False
NODE_ROWS = [r for r in NODE_ROWS if r["order"] not in gap_ids]

# ---------- 订单级派生字段 ----------
order_by_id = {o["id"]: o for o in ORDERS}
for o in ORDERS:
    o["family"] = None
    o["priority"] = "在途" if o["status"] == "在途" else priority_of(
        o["delay_days"], o["otype"], o["ltype"], o["amount"])
# 延误且有节点数据的订单 → 归因家族（argmax 增量滞留，并列取最先节点）
node_by_order = defaultdict(list)
for r in NODE_ROWS:
    node_by_order[r["order"]].append(r)
for o in ORDERS:
    if o["delay_days"] > 0 and o["node_data"]:
        rows = sorted(node_by_order[o["id"]], key=lambda r: NODE_CODES.index(r["node"]))
        best, best_inc = None, None
        for r in rows:
            inc = (r["actual"] - r["pactual"]).days - (r["plan"] - r["pplan"]).days
            r["inc"] = inc
            if best_inc is None or inc > best_inc:
                best, best_inc = r["node"], inc
        assert best is not None and best_inc >= 1, (o["id"], best_inc)
        o["family"] = family_of(best, o["ltype"])
        o["bneck_node"] = best
        # 勾稽：瓶颈增量滞留=延误天数（单瓶颈注入）
        assert best_inc == o["delay_days"], (o["id"], best_inc, o["delay_days"])

# ---------- 汇总与断言 ----------
CNT_STATUS = Counter(o["status"] for o in ORDERS)
SIGNED = [o for o in ORDERS if o["status"] == "已签收"]
TRANSIT = [o for o in ORDERS if o["status"] == "在途"]
DELAYED = [o for o in SIGNED if o["delay_days"] > 0]
EARLY = [o for o in SIGNED if o["delay_days"] < 0]
NORMAL = [o for o in SIGNED if o["delay_days"] == 0]
ATTRIBUTED = [o for o in DELAYED if o["node_data"]]
UNATTRIBUTED = [o for o in DELAYED if not o["node_data"]]
CNT_PRI = Counter(o["priority"] for o in DELAYED)
CNT_FAM = Counter(o["family"] for o in ATTRIBUTED)
CELL_N = {(l, p): sum(1 for o in ORDERS if o["lcode"] == l and o["period"] == p)
          for l in LINE_DEFS for p in PERIOD_DEFS}
assert len(ORDERS) == sum(CELL_COUNTS[l][i] for l in LINE_DEFS for i in range(4)) == 217
assert len(SIGNED) + len(TRANSIT) == len(ORDERS)
assert len(DELAYED) == len(ATTRIBUTED) + len(UNATTRIBUTED)
assert all(o["family"] for o in ATTRIBUTED)
assert len(UNATTRIBUTED) == sum(1 for o in DELAYED if o["id"] in gap_ids)
# 计数闭合：家族分布合计=已归因延误数；优先级分布合计=延误数
assert sum(CNT_FAM.values()) == len(ATTRIBUTED)
assert sum(CNT_PRI.values()) == len(DELAYED)
# 金额勾稽：签收单金额合计=复算口径合计（快照=复算同源）
AMT_SIGNED = sum((D(str(o["amount"])) for o in SIGNED), D("0.00"))
AMT_ALL = sum((D(str(o["amount"])) for o in ORDERS), D("0.00"))
assert AMT_SIGNED > 0 and AMT_ALL >= AMT_SIGNED
print("orders=", len(ORDERS), "signed=", len(SIGNED), "transit=", len(TRANSIT),
      "delayed=", len(DELAYED), "early=", len(EARLY), "normal=", len(NORMAL))
print("attributed=", len(ATTRIBUTED), "unattributed=", len(UNATTRIBUTED),
      "priorities=", dict(CNT_PRI), "families=", dict(CNT_FAM))
print("node_rows=", len(NODE_ROWS), "orders_with_nodes=", len(node_by_order))
print("gap_ids=", sorted(gap_ids))
# 诊断：分线路类型×期间的延误率
for lt in ("国内", "跨境"):
    for pg in ("常态", "峰值"):
        grp = [o for o in SIGNED if o["ltype"] == lt and o["pgroup"] == pg]
        dl = [o for o in grp if o["delay_days"] > 0]
        print(f"  {lt}/{pg}: signed={len(grp)} delayed={len(dl)} rate={len(dl)/max(len(grp),1):.4f}")
# CB 延误单归因分布
cb_del = [o for o in ATTRIBUTED if o["ltype"] == "跨境"]
print("  CB attributed families:", dict(Counter(o["family"] for o in cb_del)))
dom_del = [o for o in ATTRIBUTED if o["ltype"] == "国内"]
print("  DOM attributed families:", dict(Counter(o["family"] for o in dom_del)))

# ---------- workbook helpers ----------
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
    expr=expr.replace('&','+')   # Excel & 拼接 → Python +（字面量已占位，不受影响）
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

# ---------- attachments ----------
# 附件01：延误识别任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"延误识别任务书",f"{ENTITY} · 订单履约延误专项识别任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）订单履约与物流运营条线"],
 ["监控对象","6条履约线路（跨境小包美线/欧线/东南亚线+国内干线华东/华南/西南线）×4个期间订单台账"],
 ["监控性质","大促峰值+跨境线路延误专项识别：常态期A/常态期B为常态基线，618峰值期/双11峰值期为峰值窗口"],
 ["报告基准日",REPORT_DATE.isoformat()],
 ["识别范围","台账期内全部订单须完成延误判定；已签收订单进入延误识别、归因与分级；在途订单单列"],
 ["输出","大促峰值跨境线路延误专项识别报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"期间与口径",f"{ENTITY} · 期间窗口与延误判定口径",["口径项","规则","说明"],[
 ["期间划分","常态期A=2026-04-01~05-31；618峰值期=2026-06-01~06-30；常态期B=2026-09-01~10-31；双11峰值期=2026-11-01~11-30","下单日落入哪个窗口即归哪个期间；峰值=618+双11两窗口合并对比，常态=常态A+常态B合并对比"],
 ["承诺送达日","承诺送达日=下单日+线路标准时效天数","线路标准时效见附件04；急单/标品不改变承诺时效"],
 ["延误判定","实际签收日>承诺送达日 → 延误订单","已签收订单才判定；在途订单不判延误、单列"],
 ["延误天数","延误天数=实际签收日-承诺送达日（整天差）","正数=延误天数；0=正常签收；负数=提前签收"],
 ["签收口径","延误率分母=已签收订单数","在途订单不计入延误率分母"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比/比率保留6位小数","天数为整数"],
 ["勾稽要求","分项合计=合计；家族分布合计=已归因延误数；优先级分布合计=延误数","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"阈值与分档标准",f"{ENTITY} · 分级优先级与覆盖核查标准",["项目","阈值/规则","判定说明"],[
 ["高值单线","订单金额≥600.00元","高值单=金额达到或超过该线"],
 ["P0-一级紧急","延误天数≥5；或急单且延误天数≥3；或跨境线路且延误天数≥4；或高值单且延误天数≥3","满足其一即P0"],
 ["P1-二级优先","延误天数≥3；或急单且延误天数=2；或跨境线路且延误天数=2；或高值单且延误天数=2","未命中P0且满足其一即P1"],
 ["P2-三级跟踪","延误天数≥1且未命中P0/P1","其余延误单"],
 ["优先级互斥","按P0→P1→P2顺序判定，先命中先定级","非延误订单不分级，标记—"],
 ["原因家族","仓内出库→仓配衔接延误；干线节点→干线拥堵延误；清关节点(跨境)→清关延误；分拨节点(国内)→分拨积压延误；末端派送/签收节点→末端派送延误","归因节点=该订单节点增量滞留天数最大者，并列取最先发生节点"],
 ["节点增量滞留","增量滞留天数=（实际完成日-前节点实际完成日）-（计划完成日-前节点计划完成日）","度量节点自身超期，剔除上游传导"],
 ["覆盖核查","已签收订单须节点轨迹完整（5节点）；延误订单须完成归因；在途订单豁免判定但须列入台账","覆盖缺口=节点缺失/归因缺口，须逐单列明"]],
 [22,52,72])
wb.save(os.path.join(ATT,"附件01_延误识别任务书与口径规则.xlsx"))

# 附件02：订单履约总台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
ord_rows=[[o["id"],o["channel"],o["lcode"],o["lname"],o["ltype"],o["period"],
           o["order_date"],o["otype"],f2(o["amount"]),
           (o["sign_date"] if o["sign_date"] else None),o["status"]] for o in ORDERS]
sheet_table(wb,"订单明细",f"{ENTITY} · 订单履约总台账（{len(ORDERS)}笔）",
 ["订单号","渠道","线路代码","线路名称","线路类型","期间","下单日","订单类型","订单金额","实际签收日","履约状态"],
 ord_rows,[20,10,10,18,10,10,12,10,12,12,10],
 {7:DATEFMT,10:DATEFMT,9:NUM2},
 ["承诺送达日不在台账中列示，按附件01口径=下单日+附件04线路标准时效计算；在途订单实际签收日留空。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 订单台账口径",["字段","说明"],[
 ["订单号","SO+下单日YYYYMMDD+4位流水，全局唯一"],
 ["渠道","天猫/抖音/京东/拼多多为国内渠道；天猫国际/独立站走跨境小包线路"],
 ["线路类型","跨境=跨境小包线路（含清关环节）；国内=国内干线线路（含分拨环节）"],
 ["期间","按下单日落入附件01期间窗口归类；峰值=618+双11"],
 ["订单类型","急单=时效敏感标记，用于分级优先级判定；不改变承诺时效"],
 ["订单金额","含税订单金额，单位元；≥600元为高值单"],
 ["实际签收日","签收确认日；在途订单为空"],
 ["履约状态","已签收/在途；在途订单不参与延误判定"]],
 [16,110])
wb.save(os.path.join(ATT,"附件02_订单履约总台账.xlsx"))
print("attachments 01-02 saved")

# 附件03：履约节点轨迹台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
node_rows=[[r["order"],r["node"],r["nname"],r["plan"],r["actual"]] for r in NODE_ROWS]
sheet_table(wb,"节点明细",f"{ENTITY} · 履约节点轨迹台账（{len(NODE_ROWS)}行）",
 ["订单号","节点代码","节点名称","计划完成日","实际完成日"],
 node_rows,[20,10,14,12,12],{4:DATEFMT,5:DATEFMT},
 ["每笔订单5个节点：O1仓内出库→O2干线(国际/国内)→O3清关/分拨→O4末端派送→O5签收确认；在途订单仅已完成节点有记录；节点上报缺失订单无记录。"])
sheet_table(wb,"节点口径",f"{ENTITY} · 节点轨迹口径",["项目","口径","说明"],[
 ["节点序列","O1仓内出库→O2干线运输→O3清关(跨境)/分拨(国内)→O4末端派送→O5签收确认","各线路节点名称按线路类型区分"],
 ["计划完成日","按线路标准时效拆分的节点计划节点","节点计划完成日=下单日+该节点计划偏移天数"],
 ["实际完成日","节点实际完结日","在途订单未到节点无记录；签收节点实际完成日=订单实际签收日"],
 ["增量滞留","（实际-前实际）-（计划-前计划）","前节点为上一节点，O1前节点为下单日；衡量节点自身超期、剔除上游传导"],
 ["归因规则","延误订单取增量滞留最大节点为瓶颈节点","并列取最先发生节点；节点→原因家族映射见附件01/05"]],
 [14,44,72])
wb.save(os.path.join(ATT,"附件03_履约节点轨迹台账.xlsx"))

# 附件04：线路标准时效与峰值运力基线
wb=openpyxl.Workbook(); wb.remove(wb.active)
# 运力基线（设计口径，非实际结果）
CAPACITY = {
    "L01": ("日均120单","日均200单"), "L02": ("日均90单","日均150单"),
    "L03": ("日均140单","日均220单"), "L04": ("日均900单","日均1500单"),
    "L05": ("日均700单","日均1200单"), "L06": ("日均600单","日均1000单"),
}
line_rows=[]
for l in LINES:
    cap_n, cap_p = CAPACITY[l[0]]
    node_desc = "→".join(NODE_NAMES[c] if c in ("O1","O4","O5") else NODE_NAMES[c][l[2]] for c in NODE_CODES)
    line_rows.append([l[0],l[1],l[2],l[3],node_desc,cap_n,cap_p])
sheet_table(wb,"线路标准时效",f"{ENTITY} · 线路标准时效与峰值运力基线",
 ["线路代码","线路名称","线路类型","承诺时效天数","节点构成","常态设计日均单量","峰值设计日均单量"],
 line_rows,[10,18,10,12,60,16,16],{4:INT},
 ["承诺时效天数=承诺送达日-下单日；节点计划偏移合计=承诺时效天数；运力为设计口径非实际吞吐。"])
sheet_table(wb,"峰值基线口径",f"{ENTITY} · 峰值基线对比口径",["项目","口径","说明"],[
 ["峰值窗口","618峰值期(2026-06)+双11峰值期(2026-11)","两个峰值窗口合并为峰值组"],
 ["常态基线","常态期A(2026-04~05)+常态期B(2026-09~10)","两个常态窗口合并为常态组"],
 ["对比指标","签收订单数、延误订单数、延误率、平均延误天数、P0/P1/P2分布、主要归因家族","峰值组与常态组同口径对比"],
 ["延误率","延误订单数/已签收订单数","在途订单不计分母"],
 ["平均延误天数","延误订单延误天数合计/延误订单数","仅统计已归因口径一致"],
 ["设计运力","常态/峰值设计日均单量为线路规划口径","用于容量背景参照，不替代实际延误统计"]],
 [16,52,72])
wb.save(os.path.join(ATT,"附件04_线路标准时效与峰值运力基线.xlsx"))

# 附件05：分级优先级与覆盖核查规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"优先级判定矩阵",f"{ENTITY} · 分级优先级判定矩阵（互斥，按序判定）",
 ["优先级","判定条件（满足其一）","处置含义"],[
 ["P0-一级紧急","延误天数≥5；或急单且延误天数≥3；或跨境线路且延误天数≥4；或高值单(≥600元)且延误天数≥3","立即升级：客服主动触达+物流专员介入干预"],
 ["P1-二级优先","延误天数≥3；或急单且延误天数=2；或跨境线路且延误天数=2；或高值单且延误天数=2","优先跟进：48小时内给出处理方案"],
 ["P2-三级跟踪","延误天数≥1且未命中P0/P1","常规跟踪：纳入线路延误台账周度复盘"],
 ["—","延误天数≤0（正常/提前签收）或在途订单","不进入优先级分级"]],
 [14,80,56])
sheet_table(wb,"原因家族映射矩阵",f"{ENTITY} · 节点→原因家族映射矩阵",
 ["节点代码","节点名称(跨境)","节点名称(国内)","原因家族","说明"],[
 ["O1","仓内出库","仓内出库","仓配衔接延误","仓内作业/出库环节超期"],
 ["O2","国际干线","国内干线","干线拥堵延误","干线运输环节拥堵超期"],
 ["O3","目的国清关","分拨中心","清关延误(跨境)/分拨积压延误(国内)","按线路类型分化"],
 ["O4","末端派送","末端派送","末端派送延误","末端派送环节超期"],
 ["O5","签收确认","签收确认","末端派送延误","签收环节归入末端派送家族"]],
 [10,14,14,40,52])
sheet_table(wb,"覆盖核查规则",f"{ENTITY} · 异常单覆盖核查规则",
 ["核查项","口径","判定"],[
 ["订单闭环","已签收订单=台账订单-在途订单","已签收订单全部进入延误复算"],
 ["节点轨迹完整","已签收订单节点行数=5","<5为节点缺失，列入覆盖缺口"],
 ["归因覆盖","延误订单须有归因家族","无节点数据的延误单为归因缺口，逐单列明"],
 ["在途豁免","在途订单不判延误、不分级","须列入台账与覆盖核查，承诺送达日可复算"],
 ["矩阵空洞","6线路×4期间=24格","订单数=0的格为数据空洞，须标注"],
 ["勾稽闭合","签收+在途=总订单；家族合计=已归因；优先级合计=延误数","差异必须为0"]],
 [16,56,56])
wb.save(os.path.join(ATT,"附件05_分级优先级与覆盖核查规则矩阵.xlsx"))
print("attachments 03-05 saved")

# ---------- deliverable ----------
SIGNED = sorted(SIGNED, key=lambda o: o["idx"])
ATTR_DELAYED = sorted([o for o in DELAYED if o["node_data"]], key=lambda o: o["idx"])
SNAP0, SNAP_END = 25, 25 + len(ORDERS) - 1
JS0, JS_END = 4, 4 + len(SIGNED) - 1
JG0, JG_END = 4, 4 + len(ATTR_DELAYED) - 1
JN0, JN_END = 4, 4 + len(NODE_ROWS) - 1
JL_END = 4 + 24 - 1
snap_of = {o["id"]: SNAP0 + o["idx"] for o in ORDERS}
signed_of = {o["id"]: JS0 + i for i, o in enumerate(SIGNED)}
attr_of = {o["id"]: JG0 + i for i, o in enumerate(ATTR_DELAYED)}
SNAP = "'识别说明'"
JS = "'订单延误复算'"
JG = "'延误归因明细'"
JN = "'节点滞留复算'"
JL = "'线路延误归因'"
JD = "'峰值常态对比'"
FK = "'覆盖核查'"
GK = "'识别结论总览'"
SNAP_ORD = f"{SNAP}!$A${SNAP0}:$L${SNAP_END}"
JS_ALL = f"{JS}!$A${JS0}:$S${JS_END}"
JN_ALL = f"{JN}!$A${JN0}:$I${JN_END}"
JL_ALL = f"{JL}!$A${JL0 if False else 4}:$Q${JL_END}"

# 识别说明（公式底稿快照）
wb=openpyxl.Workbook(); ws=wb.active; ws.title="识别说明"
ws.cell(1,1,f"{ENTITY} · 延误识别计算底稿快照").font=TF; ws.merge_cells("A1:L1")
ws.cell(3,1,"本表为复算公式唯一数据源：期间对照（行7-10）、线路时效表（行14-19）、订单快照（行25-241，217笔含在途）。"
              "节点轨迹底稿见「节点滞留复算」表；口径见附件01。平台能力选项数量/顺序以领取时为准。").font=NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height=30
for j,h in enumerate(["期间","分组","开始日","结束日"],1): put(ws,6,j,h,bold=True,fill=HDR)
for i,(pname,pgroup,ps,pe) in enumerate(PERIODS):
    for j,v in enumerate([pname,pgroup,dt(ps),dt(pe)],1):
        put(ws,7+i,j,v,fmt=DATEFMT if j>=3 else None)
for j,h in enumerate(["线路代码","线路名称","线路类型","承诺时效天数"],1): put(ws,13,j,h,bold=True,fill=HDR)
for i,l in enumerate(LINES):
    for j,v in enumerate([l[0],l[1],l[2],l[3]],1):
        put(ws,14+i,j,v,fmt=INT if j==4 else None)
for k,n in enumerate(["口径：承诺送达日=下单日+线路标准时效天数；延误天数=实际签收日-承诺送达日（整天）。",
                      "口径：已签收订单判延误（>0延误/0正常/<0提前）；在途订单不判延误、单列覆盖核查。",
                      "口径：原因家族由节点增量滞留最大者归因；分级优先级P0/P1/P2互斥按序判定；高值单=金额≥600元。"],21):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=7)
for j,h in enumerate(["订单号","渠道","线路代码","线路名称","线路类型","期间","期间分组","下单日","订单类型","订单金额","实际签收日","履约状态"],1):
    put(ws,24,j,h,bold=True,fill=HDR)
ws.row_dimensions[24].height=30
for i,o in enumerate(ORDERS):
    r=SNAP0+i
    vals=[o["id"],o["channel"],o["lcode"],o["lname"],o["ltype"],o["period"],o["pgroup"],
          o["order_date"],o["otype"],f2(o["amount"]),o["sign_date"],o["status"]]
    fmts={8:DATEFMT,10:DATEFMT,11:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[20,10,10,18,10,10,10,12,10,12,12,10]); wrap_all(ws,1); ws.freeze_panes="A25"

# 识别结论总览（参数+汇总）
ws=wb.create_sheet("识别结论总览")
ws.cell(1,1,f"{ENTITY} · 大促峰值跨境线路延误专项识别报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,DATEFMT),(4,"高值单金额线",HV_AMOUNT,NUM2),
 (5,"P0延误天数线",P0_DELAY,INT),(6,"P0急单延误天数线",P0_RUSH,INT),
 (7,"P0跨境延误天数线",P0_CB,INT),(8,"P0高值延误天数线",P0_HV,INT),
 (9,"P1延误天数线",P1_DELAY,INT),(10,"P1加成延误天数线",P1_BONUS,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,13,j,h,bold=True,fill=HDR)
P0f=f"{GK}!$B$5"; PRf=f"{GK}!$B$6"; PCf=f"{GK}!$B$7"; PHf=f"{GK}!$B$8"
P1f=f"{GK}!$B$9"; PBf=f"{GK}!$B$10"; HVf=f"{GK}!$B$4"
pri_formula=(f'=IF(N{{r}}<=0,"—",IF(OR(N{{r}}>={P0f},AND(I{{r}}="急单",N{{r}}>={PRf}),'
 f'AND(E{{r}}="跨境",N{{r}}>={PCf}),AND(J{{r}}>={HVf},N{{r}}>={PHf})),"P0",'
 f'IF(OR(N{{r}}>={P1f},AND(I{{r}}="急单",N{{r}}={PBf}),AND(E{{r}}="跨境",N{{r}}={PBf}),'
 f'AND(J{{r}}>={HVf},N{{r}}={PBf})),"P1","P2")))')
print("priority formula template ready")
# 订单延误复算（已签收订单）
ws=wb.create_sheet("订单延误复算")
DH=["订单号","渠道","线路代码","线路名称","线路类型","期间","期间分组","下单日","订单类型","订单金额","实际签收日","履约状态","承诺送达日","延误天数","是否延误","优先级","节点行数","是否提前签收","节点轨迹完整"]
ws.cell(1,1,f"{ENTITY} · 订单延误复算（已签收{len(SIGNED)}笔）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(DH))
for j,h in enumerate(DH,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,o in enumerate(SIGNED):
    r=JS0+i; sr=snap_of[o["id"]]
    vals=[o["id"],
      (f"={SNAP}!B{sr}",o["channel"]),(f"={SNAP}!C{sr}",o["lcode"]),(f"={SNAP}!D{sr}",o["lname"]),
      (f"={SNAP}!E{sr}",o["ltype"]),(f"={SNAP}!F{sr}",o["period"]),(f"={SNAP}!G{sr}",o["pgroup"]),
      (f"={SNAP}!H{sr}",xserial(o["order_date"])),(f"={SNAP}!I{sr}",o["otype"]),
      (f"={SNAP}!J{sr}",f2(o["amount"])),(f"={SNAP}!K{sr}",xserial(o["sign_date"])),
      (f"={SNAP}!L{sr}",o["status"]),
      (f"=H{r}+VLOOKUP(C{r},{SNAP}!$A$14:$D$19,4,FALSE)",xserial(o["promise_date"])),
      (f"=K{r}-M{r}",o["delay_days"]),
      (f"=IF(N{r}>0,1,0)",1 if o["delay_days"]>0 else 0),
      (pri_formula.format(r=r),o["priority"] if o["delay_days"]>0 else "—"),
      (f"=COUNTIFS({JN}!$B${JN0}:$B${JN_END},A{r})",5 if o["node_data"] else 0),
      (f"=IF(N{r}<0,1,0)",1 if o["delay_days"]<0 else 0),
      (f"=IF(Q{r}>=5,1,0)",1 if (o["node_data"] and o["status"]=="已签收") else 0)]
    fmts={8:DATEFMT,11:DATEFMT,13:DATEFMT,14:INT,15:INT,17:INT,18:INT,19:INT,10:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,JS_END+2,1,"校验：延误天数=签收日-承诺日；优先级P0→P1→P2互斥；节点行数=5为轨迹完整。",bold=False).font=NF
ws.merge_cells(start_row=JS_END+2,start_column=1,end_row=JS_END+2,end_column=8)
autowidth(ws,[20,9,9,17,9,9,9,11,9,11,11,9,11,9,9,9,9,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 延误归因明细（延误且有节点数据的订单）
ws=wb.create_sheet("延误归因明细")
JH=["订单号","线路代码","线路类型","期间","订单类型","订单金额","延误天数","滞留O1","滞留O2","滞留O3","滞留O4","滞留O5","归因节点","归因家族","优先级"]
ws.cell(1,1,f"{ENTITY} · 延误订单归因明细（{len(ATTR_DELAYED)}笔）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(JH))
for j,h in enumerate(JH,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
exp_dwell={}
for o in ATTR_DELAYED:
    rows=sorted(node_by_order[o["id"]],key=lambda x:NODE_CODES.index(x["node"]))
    exp_dwell[o["id"]]={}
    for nr in rows:
        exp_dwell[o["id"]][nr["node"]]=(nr["actual"]-nr["pactual"]).days-(nr["plan"]-nr["pplan"]).days
for i,o in enumerate(ATTR_DELAYED):
    r=JG0+i
    dw=exp_dwell[o["id"]]
    maxnode=max(dw,key=lambda k:(dw[k],-NODE_CODES.index(k)))
    vals=[o["id"],
      (f"=VLOOKUP(A{r},{SNAP_ORD},3,FALSE)",o["lcode"]),
      (f"=VLOOKUP(A{r},{SNAP_ORD},5,FALSE)",o["ltype"]),
      (f"=VLOOKUP(A{r},{SNAP_ORD},6,FALSE)",o["period"]),
      (f"=VLOOKUP(A{r},{SNAP_ORD},9,FALSE)",o["otype"]),
      (f"=VLOOKUP(A{r},{SNAP_ORD},10,FALSE)",f2(o["amount"])),
      (f"=VLOOKUP(A{r},{JS}!$A${JS0}:$S${JS_END},14,FALSE)",o["delay_days"]),
    ]
    for k in range(5):
        vals.append((f'=VLOOKUP($A{r}&"|O{k+1}",{JN_ALL},9,FALSE)',dw.get(f"O{k+1}",0)))
    argmax=(f'=IF(AND(H{r}=MAX(H{r}:L{r}),H{r}>0),"O1",IF(AND(I{r}=MAX(H{r}:L{r}),I{r}>0),"O2",'
            f'IF(AND(J{r}=MAX(H{r}:L{r}),J{r}>0),"O3",IF(AND(K{r}=MAX(H{r}:L{r}),K{r}>0),"O4",'
            f'IF(AND(L{r}=MAX(H{r}:L{r}),L{r}>0),"O5","—")))))')
    fam=(f'=IF(M{r}="O1","仓配衔接延误",IF(M{r}="O2","干线拥堵延误",IF(M{r}="O3",'
         f'IF(C{r}="跨境","清关延误","分拨积压延误"),"末端派送延误")))')
    vals += [(argmax,maxnode),(fam,family_of(maxnode,o["ltype"])),
             (f"=VLOOKUP(A{r},{JS}!$A${JS0}:$S${JS_END},16,FALSE)",o["priority"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==6 else INT if j in (7,8,9,10,11,12) else None)
autowidth(ws,[20,9,9,9,9,11,9,9,9,9,9,9,9,16,9]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets 复算/归因 done")
# 节点滞留复算（节点轨迹底稿+增量滞留公式）
ws=wb.create_sheet("节点滞留复算")
NH=["键","订单号","节点代码","节点名称","计划完成日","实际完成日","前节点计划完成日","前节点实际完成日","增量滞留天数"]
ws.cell(1,1,f"{ENTITY} · 节点轨迹与增量滞留复算（{len(NODE_ROWS)}行）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(NH))
for j,h in enumerate(NH,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,r0 in enumerate(NODE_ROWS):
    r=JN0+i
    vals=[f'{r0["order"]}|{r0["node"]}',r0["order"],r0["node"],r0["nname"],
          r0["plan"],r0["actual"],r0["pplan"],r0["pactual"],
          (f"=F{r}-H{r}-E{r}+G{r}",(r0["actual"]-r0["pactual"]).days-(r0["plan"]-r0["pplan"]).days)]
    fmts={5:DATEFMT,6:DATEFMT,7:DATEFMT,8:DATEFMT,9:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,JN_END+2,1,"口径：增量滞留天数=（实际完成日-前节点实际完成日）-（计划完成日-前节点计划完成日）；O1前节点=下单日。",).font=NF
ws.merge_cells(start_row=JN_END+2,start_column=1,end_row=JN_END+2,end_column=9)
autowidth(ws,[22,20,9,14,12,12,14,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 线路延误归因（6线×4期=24格）
ws=wb.create_sheet("线路延误归因")
LH=["线路代码","线路名称","线路类型","期间","签收订单数","在途订单数","延误订单数","延误率","平均延误天数",
    "干线拥堵延误数","清关延误数","分拨积压延误数","仓配衔接延误数","末端派送延误数","数据空洞","主要归因家族","P0订单数"]
ws.cell(1,1,f"{ENTITY} · 线路×期间延误归因（24格）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(LH))
for j,h in enumerate(LH,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
r=4
for l in LINES:
    for p in PERIODS:
        lcode,pname=l[0],p[0]
        exp={k:sum(1 for o in SIGNED if o["lcode"]==lcode and o["period"]==pname and o["delay_days"]>0 and o["family"]==k) for k in FAMILIES}
        dly=[o for o in SIGNED if o["lcode"]==lcode and o["period"]==pname and o["delay_days"]>0]
        sgn=sum(1 for o in SIGNED if o["lcode"]==lcode and o["period"]==pname)
        trn=sum(1 for o in TRANSIT if o["lcode"]==lcode and o["period"]==pname)
        dl=sum(o["delay_days"] for o in dly)
        rate=dl*0+ (len(dly)/sgn if sgn else 0)
        avg=dl/len(dly) if dly else 0.0
        mx=max(exp.values()) if exp else 0
        top=next((k for k in FAMILIES if exp.get(k,0)==mx and mx>0),"—")
        vals=[lcode,l[1],l[2],pname,
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},D{r},{JS}!$C$4:$C${JS_END},A{r})",sgn),
          (f"=COUNTIFS({SNAP}!$F${SNAP0}:$F${SNAP_END},D{r},{SNAP}!$C${SNAP0}:$C${SNAP_END},A{r},{SNAP}!$L${SNAP0}:$L${SNAP_END},\"在途\")",trn),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},D{r},{JS}!$C$4:$C${JS_END},A{r},{JS}!$O$4:$O${JS_END},1)",len(dly)),
          (f"=G{r}/MAX(E{r},1)",rate),
          (f"=SUMIFS({JS}!$N$4:$N${JS_END},{JS}!$O$4:$O${JS_END},1,{JS}!$F$4:$F${JS_END},D{r},{JS}!$C$4:$C${JS_END},A{r})/MAX(G{r},1)",avg),
        ]
        for k in FAMILIES:
            vals.append((f"=COUNTIFS({JG}!$D$4:$D${JG_END},D{r},{JG}!$B$4:$B${JG_END},A{r},{JG}!$N$4:$N${JG_END},\"{k}\")",exp.get(k,0)))
        vals += [
          (f"=IF(E{r}=0,1,0)",1 if sgn==0 else 0),
          (f"=IF(SUM(J{r}:N{r})=0,\"—\",IF(J{r}=MAX(J{r}:N{r}),\"干线拥堵延误\",IF(K{r}=MAX(J{r}:N{r}),\"清关延误\",IF(L{r}=MAX(J{r}:N{r}),\"分拨积压延误\",IF(M{r}=MAX(J{r}:N{r}),\"仓配衔接延误\",\"末端派送延误\")))))",top),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},D{r},{JS}!$C$4:$C${JS_END},A{r},{JS}!$P$4:$P${JS_END},\"P0\")",sum(1 for o in dly if o["priority"]=="P0"))]
        fmts={5:INT,6:INT,7:INT,8:PCT6,9:NUM2,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,17:INT}
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
        r+=1
assert r-1==JL_END
autowidth(ws,[9,17,9,9,10,10,10,10,12,12,10,12,12,12,9,15,9]); wrap_all(ws,1); ws.freeze_panes="A4"

# 峰值常态对比（4期间+峰值合计+常态合计）
ws=wb.create_sheet("峰值常态对比")
CJ=["期间/分组","签收订单数","在途订单数","延误订单数","延误率","平均延误天数","延误天数合计","P0订单数","P1订单数","P2订单数","提前签收数"]
ws.cell(1,1,f"{ENTITY} · 峰值窗口 vs 常态基线对比").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(CJ))
for j,h in enumerate(CJ,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
def cmp_row(r,label,periods_sel,agg=False):
    if not agg:
        pn=periods_sel[0]
        sgn=sum(1 for o in SIGNED if o["period"]==pn); trn=sum(1 for o in TRANSIT if o["period"]==pn)
        dly=[o for o in SIGNED if o["period"]==pn and o["delay_days"]>0]
        vals=[label,
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r})",sgn),
          (f"=COUNTIFS({SNAP}!$F${SNAP0}:$F${SNAP_END},A{r},{SNAP}!$L${SNAP0}:$L${SNAP_END},\"在途\")",trn),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r},{JS}!$O$4:$O${JS_END},1)",len(dly)),
          (f"=D{r}/MAX(B{r},1)",len(dly)/sgn if sgn else 0.0),
          (f"=G{r}/MAX(D{r},1)",(sum(o['delay_days'] for o in dly)/len(dly)) if dly else 0.0),
          (f"=SUMIFS({JS}!$N$4:$N${JS_END},{JS}!$O$4:$O${JS_END},1,{JS}!$F$4:$F${JS_END},A{r})",sum(o['delay_days'] for o in dly)),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r},{JS}!$P$4:$P${JS_END},\"P0\")",sum(1 for o in dly if o["priority"]=="P0")),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r},{JS}!$P$4:$P${JS_END},\"P1\")",sum(1 for o in dly if o["priority"]=="P1")),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r},{JS}!$P$4:$P${JS_END},\"P2\")",sum(1 for o in dly if o["priority"]=="P2")),
          (f"=COUNTIFS({JS}!$F$4:$F${JS_END},A{r},{JS}!$R$4:$R${JS_END},1)",sum(1 for o in SIGNED if o["period"]==pn and o["delay_days"]<0))]
    else:
        p1n,p2n=periods_sel
        r1,r2=JD_ROWS[p1n],JD_ROWS[p2n]
        dly1=[o for o in SIGNED if o["period"]==p1n and o["delay_days"]>0]; dly2=[o for o in SIGNED if o["period"]==p2n and o["delay_days"]>0]
        vals=[label,
          (f"=B{r1}+B{r2}",None),(f"=C{r1}+C{r2}",None),(f"=D{r1}+D{r2}",None),
          (f"=D{r}/MAX(B{r},1)",None),(f"=G{r}/MAX(D{r},1)",None),(f"=G{r1}+G{r2}",None),
          (f"=H{r1}+H{r2}",None),(f"=I{r1}+I{r2}",None),(f"=J{r1}+J{r2}",None),(f"=K{r1}+K{r2}",None)]
    fmts={2:INT,3:INT,4:INT,5:PCT6,6:NUM2,7:INT,8:INT,9:INT,10:INT,11:INT}
    for j,v in enumerate(vals,1):
        if isinstance(v,tuple) and v[1] is None:
            # 聚合行：先放公式占位，期望值稍后统一回填
            put(ws,r,j,v[0],fmt=fmts.get(j))
        else:
            put(ws,r,j,v,fmt=fmts.get(j))
JD_ROWS={}
for i,pn in enumerate([p[0] for p in PERIODS]):
    JD_ROWS[pn]=4+i
cmp_row(4,"常态期A",["常态期A"]); cmp_row(5,"618峰值期",["618峰值期"]); cmp_row(6,"常态期B",["常态期B"]); cmp_row(7,"双11峰值期",["双11峰值期"])
cmp_row(8,"峰值合计(618+双11)",["618峰值期","双11峰值期"],agg=True)
cmp_row(9,"常态合计(常态A+常态B)",["常态期A","常态期B"],agg=True)
# 聚合行期望值回填：重算
for r,ps in [(8,["618峰值期","双11峰值期"]),(9,["常态期A","常态期B"])]:
    sgn=sum(1 for o in SIGNED if o["period"] in ps); trn=sum(1 for o in TRANSIT if o["period"] in ps)
    dly=[o for o in SIGNED if o["period"] in ps and o["delay_days"]>0]
    expvals=[sum(1 for o in SIGNED if o["period"]==ps[0])+sum(1 for o in SIGNED if o["period"]==ps[1]),
             trn,len(dly),len(dly)/sgn if sgn else 0.0,
             (sum(o['delay_days'] for o in dly)/len(dly)) if dly else 0.0,
             sum(o['delay_days'] for o in dly),
             sum(1 for o in dly if o["priority"]=="P0"),sum(1 for o in dly if o["priority"]=="P1"),
             sum(1 for o in dly if o["priority"]=="P2"),sum(1 for o in SIGNED if o["period"] in ps and o["delay_days"]<0)]
    # 覆盖已写公式的期望缓存：删除重写该行公式单元格并带值
    for j,ev in enumerate(expvals,2):
        col=get_column_letter(j); coord=f"{col}{r}"
        ws[coord].value=ws[coord].value  # 保留公式
        # 重新注册期望值
        key=(ws.title,coord); CACHE[key]=ev; EXPECT[key]=ev
put(ws,11,1,"峰值-常态延误率差",bold=True)
put(ws,11,5,(f"=E8-E9",0.0),fmt=PCT6); put(ws,11,6,(f"=F8-F9",0.0),fmt=NUM2)
# 上面两行期望值需回填
sgn_p=sum(1 for o in SIGNED if o["pgroup"]=="峰值"); dly_p=[o for o in SIGNED if o["pgroup"]=="峰值" and o["delay_days"]>0]
sgn_n=sum(1 for o in SIGNED if o["pgroup"]=="常态"); dly_n=[o for o in SIGNED if o["pgroup"]=="常态" and o["delay_days"]>0]
CACHE[(ws.title,"E11")]=len(dly_p)/sgn_p-(len(dly_n)/sgn_n); EXPECT[(ws.title,"E11")]=CACHE[(ws.title,"E11")]
CACHE[(ws.title,"F11")]=(sum(o['delay_days'] for o in dly_p)/len(dly_p))-(sum(o['delay_days'] for o in dly_n)/len(dly_n)); EXPECT[(ws.title,"F11")]=CACHE[(ws.title,"F11")]
autowidth(ws,[16,12,12,10,10,12,12,10,10,10,10,40]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets 节点/线路/对比 done")
# 覆盖核查（汇总+在途清单+签收覆盖明细）
ws=wb.create_sheet("覆盖核查")
ws.cell(1,1,f"{ENTITY} · 异常单覆盖核查").font=TF; ws.merge_cells("A1:I1")
ws.cell(3,1,"核查口径：已签收订单节点轨迹须完整（5节点）；延误订单须完成归因；在途订单豁免判定但须在台账。平台能力选项数量/顺序以领取时为准。").font=NF
ws.merge_cells("A3:I3")
for j,h in enumerate(["核查项","公式结果","期望值","说明"],1): put(ws,5,j,h,bold=True,fill=HDR)
N_SIGNED=len(SIGNED); N_DELAYED=len(DELAYED); N_ATTR=len(ATTRIBUTED); N_NODE=len(NODE_ROWS)
N_TRANSIT=len(TRANSIT); N_GAP=sum(1 for o in SIGNED if not o["node_data"])
N_GAP_DELAYED=len(UNATTRIBUTED)
metrics=[
 ("台账订单总数",f"=COUNTA({SNAP}!A{SNAP0}:A{SNAP_END})",len(ORDERS),"含在途"),
 ("已签收订单数",f"=COUNTIFS({SNAP}!L{SNAP0}:L{SNAP_END},\"已签收\")",N_SIGNED,"进入延误复算"),
 ("在途订单数",f"=COUNTIFS({SNAP}!L{SNAP0}:L{SNAP_END},\"在途\")",N_TRANSIT,"豁免判定"),
 ("延误订单数",f"=COUNTIFS({JS}!O{JS0}:O{JS_END},1)",N_DELAYED,"签收且延误天数>0"),
 ("提前签收数",f"=COUNTIFS({JS}!R{JS0}:R{JS_END},1)",len(EARLY),"延误天数<0"),
 ("正常签收数",f"=COUNTIFS({JS}!N{JS0}:N{JS_END},0)",len(NORMAL),"延误天数=0"),
 ("复算覆盖签收单",f"=COUNTA({JS}!A{JS0}:A{JS_END})",N_SIGNED,"订单延误复算行数"),
 ("节点轨迹完整订单",f"=COUNTIFS({JS}!S{JS0}:S{JS_END},1)",N_SIGNED-N_GAP,"节点行数=5"),
 ("节点缺失订单",f"=COUNTIFS({JS}!Q{JS0}:Q{JS_END},0)",N_GAP,"签收但无节点数据"),
 ("已归因延误单",f"=COUNTA({JG}!A{JG0}:A{JG_END})",N_ATTR,"延误归因明细行数"),
 ("归因缺口延误单",f"=D9-D11",N_GAP_DELAYED,"延误但无节点可归因"),
 ("归因覆盖率",f"=D11/MAX(D8,1)",N_ATTR/N_DELAYED,"已归因/延误订单"),
 ("线路×期间格数",f"=COUNTA({JL}!A4:A{JL_END})",24,"6线×4期"),
 ("数据空洞格数",f"=SUM({JL}!O4:O{JL_END})",sum(1 for l in LINES for p in PERIODS if not any(o['lcode']==l[0] and o['period']==p[0] for o in ORDERS)),"订单数=0的格"),
]
# 注意：上面引用了尚未存在的行号，改为直接写数值期望+公式引用汇总区自身行
# 简化：B列公式，C列期望值（数值），D列说明
for i,(name,fml,exp,note) in enumerate(metrics,6):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
# 修正汇总行号映射：6总数,7签收,8在途,9延误,10提前,11正常,12复算,13完整,14缺失,15已归因,16缺口,17覆盖率,18格数,19空洞
put(ws,16,2,(f"=B9-B15",N_GAP_DELAYED))   # 归因缺口=延误-已归因
put(ws,17,2,(f"=B15/MAX(B9,1)",N_ATTR/N_DELAYED))
ws["C16"]=N_GAP_DELAYED; ws["C17"]=N_ATTR/N_DELAYED
# 覆盖结论
put(ws,21,1,"覆盖结论",bold=True)
concl=(f'=IF(AND(B14=0,B16=0),"全覆盖","存在覆盖缺口")')
put(ws,21,2,(concl,"存在覆盖缺口" if (N_GAP or N_GAP_DELAYED) else "全覆盖"))
put(ws,21,3,"节点缺失+归因缺口均为0才算全覆盖")
# 在途订单清单
put(ws,24,1,"在途订单清单（豁免延误判定，承诺送达日可复算）",bold=True); ws.merge_cells("A24:I24")
for j,h in enumerate(["订单号","渠道","线路代码","线路类型","期间","下单日","订单类型","订单金额","承诺送达日"],1): put(ws,25,j,h,bold=True,fill=HDR)
for i,o in enumerate(TRANSIT):
    r=26+i
    vals=[o["id"],o["channel"],o["lcode"],o["ltype"],o["period"],o["order_date"],o["otype"],f2(o["amount"]),
          (f"=F{r}+VLOOKUP(C{r},{SNAP}!$A$14:$D$19,4,FALSE)",xserial(o["promise_date"]))]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=DATEFMT if j in (6,9) else NUM2 if j==8 else None)
# 已签收覆盖明细
t0=26+len(TRANSIT)+1
put(ws,t0,1,"已签收订单覆盖明细（节点行数/延误/优先级/覆盖标记）",bold=True); ws.merge_cells(start_row=t0,start_column=1,end_row=t0,end_column=9)
for j,h in enumerate(["订单号","线路代码","线路类型","期间","延误天数","是否延误","优先级","节点行数","覆盖标记"],1): put(ws,t0+1,j,h,bold=True,fill=HDR)
FK0=t0+2
for i,o in enumerate(SIGNED):
    r=FK0+i; jr=JS0+i; sr=snap_of[o["id"]]
    node_cnt=5 if o["node_data"] else 0
    if o["delay_days"]>0 and node_cnt<5: flag="归因缺口"; fv="归因缺口"
    elif node_cnt==0: flag="节点缺失"; fv="节点缺失"
    elif o["delay_days"]>0: flag="延误已覆盖"; fv="延误已覆盖"
    else: flag="正常"; fv="正常"
    vals=[o["id"],
      (f"={SNAP}!C{sr}",o["lcode"]),(f"={SNAP}!E{sr}",o["ltype"]),(f"={SNAP}!F{sr}",o["period"]),
      (f"={JS}!N{jr}",o["delay_days"]),(f"={JS}!O{jr}",1 if o["delay_days"]>0 else 0),
      (f"={JS}!P{jr}",o["priority"] if o["delay_days"]>0 else "—"),
      (f"=COUNTIFS({JN}!$B${JN0}:$B${JN_END},A{r})",node_cnt),
      (f'=IF(AND(F{r}=1,H{r}<5),"归因缺口",IF(H{r}=0,"节点缺失",IF(F{r}=1,"延误已覆盖","正常")))',fv)]
    fmts={5:INT,6:INT,8:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
FK_END=FK0+len(SIGNED)-1
# 覆盖标记分布校验行
put(ws,FK_END+2,1,"覆盖标记分布",bold=True)
for k,lab in enumerate(["延误已覆盖","归因缺口","节点缺失","正常"],FK_END+3):
    put(ws,k,1,lab)
    put(ws,k,2,(f'=COUNTIF(I{FK0}:I{FK_END},"{lab}")',sum(1 for o in SIGNED if ("归因缺口" if (o["delay_days"]>0 and not o["node_data"]) else "节点缺失" if not o["node_data"] else "延误已覆盖" if o["delay_days"]>0 else "正常")==lab)),fmt=INT)
autowidth(ws,[22,12,10,40,14,14,14,12,14,30,30,30,30]); wrap_all(ws,1); ws.freeze_panes="A6"
print("sheet 覆盖核查 done, FK rows",FK0,FK_END)
# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
hollow=sum(1 for l in LINES for p in PERIODS if not any(o["lcode"]==l[0] and o["period"]==p[0] for o in ORDERS))
checks=[
 ("台账订单总数",f"=COUNTA({SNAP}!A{SNAP0}:A{SNAP_END})",len(ORDERS),"签收+在途"),
 ("签收+在途闭合",f"=B4",N_SIGNED+N_TRANSIT,"与订单总数一致"),
 ("复算行数=签收数",f"=COUNTA({JS}!A{JS0}:A{JS_END})",N_SIGNED,"订单延误复算"),
 ("延误订单数",f"=COUNTIFS({JS}!O{JS0}:O{JS_END},1)",N_DELAYED,"延误天数>0"),
 ("优先级P0数",f"=COUNTIFS({JS}!P{JS0}:P{JS_END},\"P0\")",CNT_PRI["P0"],"分级判定"),
 ("优先级P1数",f"=COUNTIFS({JS}!P{JS0}:P{JS_END},\"P1\")",CNT_PRI["P1"],"分级判定"),
 ("优先级P2数",f"=COUNTIFS({JS}!P{JS0}:P{JS_END},\"P2\")",CNT_PRI["P2"],"分级判定"),
 ("优先级合计=延误数",f"=SUM(B8:B10)",N_DELAYED,"P0+P1+P2=延误订单"),
 ("归因明细行数",f"=COUNTA({JG}!A{JG0}:A{JG_END})",N_ATTR,"已归因延误单"),
 ("家族分布合计",f"=COUNTIF({JG}!N{JG0}:N{JG_END},\"干线拥堵延误\")+COUNTIF({JG}!N{JG0}:N{JG_END},\"清关延误\")+COUNTIF({JG}!N{JG0}:N{JG_END},\"分拨积压延误\")+COUNTIF({JG}!N{JG0}:N{JG_END},\"仓配衔接延误\")+COUNTIF({JG}!N{JG0}:N{JG_END},\"末端派送延误\")",N_ATTR,"五家族合计=已归因"),
 ("节点行数",f"=COUNTA({JN}!A{JN0}:A{JN_END})",N_NODE,"仅含已完成节点"),
 ("线路归因行数",f"=COUNTA({JL}!A4:A{JL_END})",24,"6线×4期"),
 ("数据空洞格数",f"=SUM({JL}!O4:O{JL_END})",hollow,"订单数=0的格"),
 ("金额勾稽差",f"=ROUND(SUM({JS}!J{JS0}:J{JS_END})-SUMIFS({SNAP}!J{SNAP0}:J{SNAP_END},{SNAP}!L{SNAP0}:L{SNAP_END},\"已签收\"),2)",0.0,"复算金额合计=快照签收金额合计"),
 ("期间订单闭合",f"=SUM({JD}!B4:B7)",N_SIGNED,"四期间签收数合计"),
]
for i,(name,fml,exp,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：签收+在途=总订单；家族分布合计=已归因延误数；优先级合计=延误数；金额勾稽差=0。",
 "在途订单豁免延误判定与分级，但须在台账与覆盖核查中列示，承诺送达日可按线路时效复算。",
 "节点上报缺失订单（签收但无节点轨迹）不参与归因，列入覆盖缺口；其余延误单全部完成归因。",
 "本报告基准日2026-12-05，双11峰值窗口已关闭，尾部订单仍在途。"]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"大促峰值跨境线路延误专项识别报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
def avg_delay(orders): return sum(o["delay_days"] for o in orders)/len(orders) if orders else 0.0
def cell_stat(lcode,pname):
    sgn=[o for o in SIGNED if o["lcode"]==lcode and o["period"]==pname]
    dly=[o for o in sgn if o["delay_days"]>0]
    trn=[o for o in TRANSIT if o["lcode"]==lcode and o["period"]==pname]
    fam={k:sum(1 for o in ATTRIBUTED if o["lcode"]==lcode and o["period"]==pname and o["family"]==k) for k in FAMILIES}
    mx=max(fam.values()); top=next((k for k in FAMILIES if fam[k]==mx and mx>0),"—")
    return dict(orders=len(sgn)+len(trn),signed=len(sgn),transit=len(trn),delayed=len(dly),
        rate=len(dly)/len(sgn) if sgn else 0.0,avg_delay=avg_delay(dly),top_family=top,families=fam,
        p0=sum(1 for o in dly if o["priority"]=="P0"),p1=sum(1 for o in dly if o["priority"]=="P1"),p2=sum(1 for o in dly if o["priority"]=="P2"))
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "orders":len(ORDERS),"signed":N_SIGNED,"transit":N_TRANSIT,
 "delayed":N_DELAYED,"early":len(EARLY),"normal":len(NORMAL),
 "attributed":N_ATTR,"unattributed":N_GAP_DELAYED,"node_gap_orders":N_GAP,
 "node_rows":N_NODE,"orders_with_nodes":len(node_by_order),
 "priorities":{k:CNT_PRI[k] for k in ["P0","P1","P2"]},
 "families":{k:CNT_FAM[k] for k in FAMILIES},
 "delay_days_total":sum(o["delay_days"] for o in DELAYED),
 "avg_delay_days":avg_delay(DELAYED),
 "amount_signed":float(AMT_SIGNED),"amount_all":float(AMT_ALL),
 "groups":{},
 "cells":{f"{l[0]}|{p[0]}":cell_stat(l[0],p[0]) for l in LINES for p in PERIODS},
 "gap_ids":sorted(gap_ids),
 "thresholds":{"hv_amount":HV_AMOUNT,"p0_delay":P0_DELAY,"p0_rush":P0_RUSH,"p0_cb":P0_CB,"p0_hv":P0_HV,
   "p1_delay":P1_DELAY,"p1_bonus":P1_BONUS},
 "attachments":["附件01_延误识别任务书与口径规则.xlsx","附件02_订单履约总台账.xlsx",
   "附件03_履约节点轨迹台账.xlsx","附件04_线路标准时效与峰值运力基线.xlsx","附件05_分级优先级与覆盖核查规则矩阵.xlsx"],
 "deliverable":"大促峰值跨境线路延误专项识别报告.xlsx",
 "formula_semantics_max_error":err,
}
for gname,plist in [("常态",["常态期A","常态期B"]),("峰值",["618峰值期","双11峰值期"])]:
    sgn=[o for o in SIGNED if o["period"] in plist]; dly=[o for o in sgn if o["delay_days"]>0]
    trn=[o for o in TRANSIT if o["period"] in plist]
    stats["groups"][gname]=dict(orders=len(sgn)+len(trn),signed=len(sgn),transit=len(trn),
        delayed=len(dly),rate=len(dly)/len(sgn) if sgn else 0.0,avg_delay=avg_delay(dly),
        delay_days_total=sum(o["delay_days"] for o in dly),
        p0=sum(1 for o in dly if o["priority"]=="P0"),p1=sum(1 for o in dly if o["priority"]=="P1"),p2=sum(1 for o in dly if o["priority"]=="P2"),
        early=sum(1 for o in sgn if o["delay_days"]<0))
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
