#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037458021273385 监控订单履约节点（棉朵BloomBaby 订单履约节点全链路监控）。

数据模型：8个履约单元 × 6个履约节点（仓库拣货/订单复核/仓库发货/干线运输/末端派送/签收确认）。
订单窗口 2026-09-01~2026-10-30（60天），监控基准时点 2026-11-02 09:00（UTC+8）。
台账=订单×节点长表：每笔监控订单沿节点链推进生成节点记录，未完成节点截至基准时点计在途滞留。
"""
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

TID = "7709037458021273385"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DT = datetime(2026, 11, 2, 9, 0)      # 监控基准时点（日报生成时点，UTC+8）
REPORT_DATE = REPORT_DT.date()
WIN_START, WIN_END = date(2026, 9, 1), date(2026, 10, 31)   # 订单窗口61天
WIN_DAYS = (WIN_END - WIN_START).days + 1                  # 60
D = lambda x: Decimal(str(x))
def hrs(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(hrs(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def iso(d): return d.date().isoformat() if isinstance(d, datetime) else d.isoformat()

# 6个履约节点（全链路顺序固定）
NODES = [("N1", "仓库拣货"), ("N2", "订单复核"), ("N3", "仓库发货"),
         ("N4", "干线运输"), ("N5", "末端派送"), ("N6", "签收确认")]
NODE_NAME = dict(NODES)
NODE_ORDER = {c: i + 1 for i, (c, _) in enumerate(NODES)}

# 滞留预警阈值（小时）：未完成节点滞留时长超过阈值即滞留预警，按线路类型×节点
DWELL_LIMIT = {
    "国内": {"N1": 8, "N2": 6, "N3": 10, "N4": 60, "N5": 48, "N6": 36},
    "跨境": {"N1": 12, "N2": 8, "N3": 16, "N4": 360, "N5": 168, "N6": 96},
    "海外": {"N1": 8, "N2": 6, "N3": 10, "N4": 72, "N5": 60, "N6": 48},
}
FAMILIES = ["库存缺货", "设备故障", "人力不足", "承运商延误", "地址信息异常", "系统故障", "极端天气"]
# 各节点异常归因家族权重（同一incident簇共用一家族）
FAMILY_W = {
    "N1": [("库存缺货", 45), ("设备故障", 25), ("人力不足", 15), ("系统故障", 10), ("极端天气", 5)],
    "N2": [("人力不足", 35), ("系统故障", 25), ("设备故障", 20), ("库存缺货", 15), ("地址信息异常", 5)],
    "N3": [("设备故障", 30), ("人力不足", 25), ("系统故障", 20), ("库存缺货", 15), ("承运商延误", 10)],
    "N4": [("承运商延误", 40), ("极端天气", 25), ("系统故障", 15), ("人力不足", 10), ("库存缺货", 10)],
    "N5": [("承运商延误", 35), ("地址信息异常", 30), ("极端天气", 15), ("人力不足", 10), ("系统故障", 10)],
    "N6": [("系统故障", 30), ("承运商延误", 25), ("地址信息异常", 20), ("人力不足", 15), ("极端天气", 10)],
}

# 履约单元：code,name,region,line_type,计划各节点时长h[6],日均订单基线
UNITS = [
    ("F01", "杭州萧山仓", "华东·杭州", "国内", [4, 2.5, 3, 30, 26, 14], 2),
    ("F02", "广州花都仓", "华南·广州", "国内", [4, 2.5, 3, 30, 26, 14], 2),
    ("F03", "郑州仓", "华中·郑州", "国内", [4.5, 2.5, 3.5, 36, 30, 16], 1),
    ("F04", "成都仓", "西南·成都", "国内", [5, 3, 4, 48, 36, 18], 1),
    ("F05", "义乌跨境仓", "华东·义乌", "跨境", [6, 4, 8, 240, 96, 48], 1),
    ("F06", "深圳保税仓", "华南·深圳", "跨境", [6, 4, 10, 288, 120, 72], 1),
    ("F07", "美国洛杉矶海外仓", "北美·洛杉矶", "海外", [4, 2.5, 3, 36, 30, 20], 2),
    ("F08", "欧洲法兰克福海外仓", "欧洲·法兰克福", "海外", [4, 2.5, 3.5, 48, 36, 24], 1),
]
UNIT = {u[0]: u for u in UNITS}
CHANNELS = {
    "国内": ["天猫", "京东", "抖音商城", "品牌官网"],
    "跨境": ["Amazon US", "Amazon DE", "Amazon UK", "TikTok Shop US",
             "TikTok Shop UK", "MercadoLibre MX"],
    "海外": ["Amazon US", "Amazon DE", "Amazon UK", "TikTok Shop US", "Shopify独立站"],
}
OTYPES = ["预售订单", "企业团购订单", "跨境小包订单", "大促活动订单", "常规订单"]
OTYPE_W = {"国内": [("企业团购订单", 30), ("预售订单", 25), ("常规订单", 30), ("大促活动订单", 15)],
           "跨境": [("跨境小包订单", 40), ("预售订单", 20), ("大促活动订单", 25), ("常规订单", 15)],
           "海外": [("常规订单", 45), ("大促活动订单", 25), ("预售订单", 15), ("跨境小包订单", 15)]}

rng = random.Random(20261102)
# 履约异常事件注入点：(单元,节点,ISO年,ISO周,作业时长放大系数)，制造超时聚集簇
_INC_W = [(2026, w) for w in range(36, 45)]
INCIDENTS = [
    # 强事件×2.6：集中在F01/F02/F07/F08/F05/F06，F03/F04仅弱事件
    ("F01", "N4", _INC_W[2], 2.6), ("F01", "N5", _INC_W[5], 2.6),
    ("F02", "N3", _INC_W[0], 2.6), ("F02", "N4", _INC_W[4], 2.6),
    ("F07", "N5", _INC_W[1], 2.6), ("F07", "N4", _INC_W[4], 2.6), ("F07", "N4", _INC_W[1], 2.6),
    ("F08", "N4", _INC_W[4], 2.6), ("F08", "N6", _INC_W[0], 2.6),
    ("F05", "N4", _INC_W[5], 2.6), ("F05", "N5", _INC_W[7], 1.9),
    ("F06", "N4", _INC_W[7], 2.6),
    # 弱事件×1.9：F03/F04/F06局部扰动
    ("F04", "N4", _INC_W[5], 1.9),
]
INC_SET = {(u, n, y, w): f for u, n, (y, w), f in INCIDENTS}
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

def pick_weighted(pairs, r):
    tot = sum(w for _, w in pairs); x = r * tot
    for k, w in pairs:
        x -= w
        if x < 0: return k
    return pairs[-1][0]

# ---------- 订单与节点记录生成 ----------
ORDERS, NROWS = [], []
o_seq = 0
for u in UNITS:
    ucode, uname, uregion, uline, pdur, base = u
    cum = []
    s = 0.0
    for h in pdur:
        s += h; cum.append(s)
    # 计划完成时点基准=下单+计划进仓3h+计划工时累计×1.42履约缓冲（pcum）
    pcum = [3.0 + c * 1.42 for c in cum]
    for off in range(WIN_DAYS):
        day = WIN_START + timedelta(days=off)
        jitter = rng.random()
        n_ord = max(0, base + (1 if jitter < 0.30 else 0) - (1 if jitter > 0.88 else 0))
        chans = CHANNELS[uline]
        for _ in range(n_ord):
            o_seq += 1
            T0 = datetime.combine(day, datetime.min.time()) + timedelta(
                hours=rng.uniform(8.0, 21.9), minutes=rng.choice([0, 15, 30, 45]))
            oid = f"BO-{o_seq:05d}"
            otype = pick_weighted(OTYPE_W[uline], rng.random())
            items = rng.choice([1, 1, 2, 2, 3, 4, 5, 6, 8])
            ORDERS.append(dict(id=oid, unit=ucode, t0=T0, channel=rng.choice(chans),
                               otype=otype, items=items, line=uline))
            o_iso = T0.isocalendar()[:2]
            # 节点链推进：arrival=前节点完成+交接排队延迟；exit=arrival+作业时长
            prev_exit = None
            for ki, (nc, nn) in enumerate(NODES):
                plan_end = T0 + timedelta(hours=pcum[ki])
                if ki == 0:
                    arrival = T0 + timedelta(hours=rng.uniform(0.5, 6.0))
                else:
                    qmax = {"N2": 1.5, "N3": 2.5, "N4": 14.0, "N5": 10.0, "N6": 5.0}[nc]
                    if uline == "跨境": qmax *= 2.0
                    elif uline == "海外": qmax *= 1.5
                    arrival = prev_exit + timedelta(hours=rng.uniform(0.0, qmax))
                jit = min(3.0, max(0.45, rng.lognormvariate(-0.28, 0.28)))
                inc_fac = INC_SET.get((ucode, nc) + o_iso)
                if inc_fac:
                    jit = min(3.5, jit * inc_fac)
                dwell_h = pdur[ki] * jit
                exit_dt = arrival + timedelta(hours=float(dwell_h))
                if exit_dt <= REPORT_DT:
                    status, a_end, entry = "已完成", exit_dt, arrival
                elif arrival <= REPORT_DT:
                    status, a_end, entry = "在途", None, arrival
                else:
                    status, a_end, entry = "待处理", None, None
                # 滞留时长：完成=完成-进入；在途=基准-进入；待处理=基准-排队起点(前节点完成/下单)
                qstart = arrival if entry is not None else (prev_exit if ki > 0 else T0)
                en = a_end if a_end is not None else REPORT_DT
                dwell_rep = hrs((en - qstart).total_seconds() / 3600.0)
                judge = a_end if a_end is not None else REPORT_DT
                overtime = 1 if judge > plan_end else 0
                dwell_lim = DWELL_LIMIT[uline][nc]
                dwell_warn = 1 if (status != "已完成" and float(dwell_rep) > dwell_lim) else 0
                NROWS.append(dict(rid=f"NR-{len(NROWS)+1:05d}", oid=oid, unit=ucode,
                                  otype=otype, line=uline, odate=T0.date(), node=nc,
                                  node_name=nn, node_seq=ki + 1, plan_end=plan_end,
                                  entry=entry, exit=a_end, status=status,
                                  dwell=float(dwell_rep), overtime=overtime,
                                  dwell_warn=dwell_warn, exc=0, alert="—", qstart=qstart))
                prev_exit = exit_dt if a_end is not None else prev_exit
                if a_end is None:
                    break          # 未到达的后续节点不入账
# ---------- 标记复算断言（超时/滞留/状态与原始时点一致） ----------
OT0 = {o["id"]: o["t0"] for o in ORDERS}
for r in NROWS:
    judge = r["exit"] if r["exit"] is not None else REPORT_DT
    assert r["overtime"] == (1 if judge > r["plan_end"] else 0), r["rid"]
    st = r["qstart"]
    en = r["exit"] if r["exit"] is not None else REPORT_DT
    assert abs(r["dwell"] - float(hrs((en - st).total_seconds() / 3600.0))) < 0.005, r["rid"]
    if r["exit"] is not None:
        assert r["status"] == "已完成"
    elif r["entry"] is not None:
        assert r["status"] == "在途"
    else:
        assert r["status"] == "待处理"
# 每订单节点行连续且以当前节点收尾；已完成订单=6行且末节点N6
by_order = defaultdict(list)
for r in NROWS:
    by_order[r["oid"]].append(r)
for oid, rows in by_order.items():
    rows.sort(key=lambda r: r["node_seq"])
    assert [r["node_seq"] for r in rows] == list(range(1, len(rows) + 1)), oid
    assert rows[-1]["status"] in ("已完成", "在途", "待处理"), oid
    if rows[-1]["status"] == "已完成":
        assert len(rows) == 6 and rows[-1]["node"] == "N6", oid
print("orders=", len(ORDERS), "node_rows=", len(NROWS))

# ---------- 异常事件与告警生成 ----------
# 异常簇=同一单元×节点×ISO周内超时记录≥3的聚集；族内共用一家族与告警单
EXC, ALERTS = [], []
used_rids = set()
clusters = []
for u in UNITS:
    ucode = u[0]
    for nc, _ in NODES:
        cand = [r for r in NROWS if r["unit"] == ucode and r["node"] == nc and r["overtime"] == 1]
        byweek = defaultdict(list)
        for r in cand:
            iso_y, iso_w, _ = r["plan_end"].isocalendar()
            byweek[(iso_y, iso_w)].append(r)
        for wk in sorted(byweek):
            members = sorted(byweek[wk], key=lambda r: -r["dwell"])
            if len(members) >= 3:
                clusters.append((ucode, nc, wk, members))
a_seq = 0
for ucode, nc, wk, members in clusters:
    a_seq += 1
    aid = f"GJ-{a_seq:04d}"
    fam = pick_weighted(FAMILY_W[nc], rng.random())
    maxdwell = max(r["dwell"] for r in members)
    size = len(members)
    level = "紧急" if (size >= 8 or maxdwell >= 96) else "重要" if size >= 4 else "一般"
    cdate = min(r["plan_end"] for r in members).date()
    age = (REPORT_DATE - cdate).days
    status = "已闭环" if age >= 21 else "处理中" if age >= 7 else "待复核"
    ALERTS.append(dict(id=aid, level=level, status=status, unit=ucode, node=nc,
                       family=fam, date=cdate, size=size))
    for r in members:
        if r["rid"] in used_rids:
            continue
        used_rids.add(r["rid"])
        r["exc"] = 1
        r["alert"] = aid
        etype = "超时完成" if r["status"] == "已完成" else ("滞留超时" if r["status"] == "在途" else "待处理超时")
        EXC.append(dict(rid=f"YC-{len(EXC)+1:04d}", node_rid=r["rid"], alert=aid, level=level,
                        status=status, unit=ucode, node=nc, node_name=r["node_name"],
                        family=fam, etype=etype, date=cdate,
                        note=f"{r['node_name']}节点计划时点{r['plan_end']:%m-%d %H:%M}已过未按时完成，纳入{aid}告警处置"))
# 断言：告警级别/状态分布非退化
cnt_level = Counter(a["level"] for a in ALERTS)
cnt_status = Counter(a["status"] for a in ALERTS)
cnt_fam = Counter(e["family"] for e in EXC)
assert len(EXC) == sum(1 for r in NROWS if r["exc"] == 1)
assert all(sum(1 for e in EXC if e["alert"] == a["id"]) >= 1 for a in ALERTS)
print("alerts=", len(ALERTS), "exc=", len(EXC), "levels=", dict(cnt_level), "status=", dict(cnt_status))
print("families=", dict(cnt_fam))
assert set(cnt_fam) == set(FAMILIES) and min(cnt_fam.values()) >= 5, cnt_fam
assert set(cnt_level) == {"紧急", "重要", "一般"} and set(cnt_status) == {"已闭环", "处理中", "待复核"}, (cnt_level, cnt_status)
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'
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
    """Excel COUNTIF/SUMIF 判据：支持 = <> > >= < <= 前缀与数值/文本比较。"""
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
                return op == "<>"          # 数值永远小于文本：仅 <> 为真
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

# ---------- 单元×节点聚合索引（断言/统计/交付物期望值共用） ----------
IDX = defaultdict(list)
for r in NROWS: IDX[(r["unit"], r["node"])].append(r)
EXC_BY_ALERT = defaultdict(list)
for e in EXC: EXC_BY_ALERT[e["alert"]].append(e)
def agg(un, nd):
    rows = IDX[(un, nd)]
    due = [r for r in rows if r["plan_end"] <= REPORT_DT]
    done = [r for r in rows if r["status"] == "已完成"]
    ot = [r for r in rows if r["overtime"] == 1]
    transit = [r for r in rows if r["status"] == "在途"]
    pending = [r for r in rows if r["status"] == "待处理"]
    exc = [r for r in rows if r["exc"] == 1]
    return dict(total=len(rows), due=len(due),
                ontime=sum(1 for r in done if r["overtime"] == 0),
                late=sum(1 for r in done if r["overtime"] == 1),
                transit=len(transit), transit_ot=sum(1 for r in transit if r["overtime"] == 1),
                pending=len(pending), pending_ot=sum(1 for r in pending if r["overtime"] == 1),
                overtime=len(ot), dwell_warn=sum(1 for r in rows if r["dwell_warn"] == 1),
                exc=len(exc),
                rate=(len(ot) / len(due)) if due else 0.0,
                dwell_sum=sum(r["dwell"] for r in rows),
                transit_dwell=sum(r["dwell"] for r in transit) + sum(r["dwell"] for r in pending),
                transit_max=max([r["dwell"] for r in transit] or [0.0]),
                alert_ids=sorted({r["alert"] for r in exc}))
AGG = {(u[0], n[0]): agg(u[0], n[0]) for u in UNITS for n in NODES}
UNIT_SUM = {}
for u in UNITS:
    ucode = u[0]
    ns = [AGG[(ucode, n[0])] for n in NODES]
    UNIT_SUM[ucode] = dict(
        records=sum(a["total"] for a in ns), due=sum(a["due"] for a in ns),
        overtime=sum(a["overtime"] for a in ns),
        rate=(sum(a["overtime"] for a in ns) / sum(a["due"] for a in ns)) if sum(a["due"] for a in ns) else 0,
        max_node_rate=max(a["rate"] for a in ns),
        watch_nodes=sum(1 for a in ns if a["rate"] > 0.10),
        warn_nodes=sum(1 for a in ns if a["rate"] > 0.18),
        severe_nodes=sum(1 for a in ns if a["rate"] > 0.28),
        exc=sum(a["exc"] for a in ns), dwell_warn=sum(a["dwell_warn"] for a in ns))
for u in UNITS:
    s = UNIT_SUM[u[0]]
    open_alerts = [a for a in ALERTS if a["unit"] == u[0] and a["status"] != "已闭环"]
    s["open_alerts"] = len(open_alerts)
    s["urgent_open"] = sum(1 for a in open_alerts if a["level"] == "紧急")
    if s["severe_nodes"] >= 1 or s["urgent_open"] >= 1 or s["exc"] >= 60:
        s["conclusion"] = "专项整改"
    elif s["warn_nodes"] >= 1 or s["watch_nodes"] >= 3 or s["open_alerts"] >= 4:
        s["conclusion"] = "预警调整"
    elif s["watch_nodes"] >= 1:
        s["conclusion"] = "关注观察"
    else:
        s["conclusion"] = "正常运行"
CNT_CONCL = Counter(s["conclusion"] for s in UNIT_SUM.values())
print("unit conclusions:", dict(CNT_CONCL))
for u in UNITS:
    s = UNIT_SUM[u[0]]
    print(u[0], u[1], "rate=%.4f" % s["rate"], "maxnode=%.4f" % s["max_node_rate"],
          "exc=", s["exc"], "open=", s["open_alerts"], "urgent=", s["urgent_open"], "->", s["conclusion"])

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "监控任务书", f"{ENTITY} · 订单履约节点监控任务书", ["项目", "内容"], [
    ["监控主体", f"{COMPANY}（品牌：{ENTITY}）履约网络"],
    ["监控对象", "8个履约单元订单履约全链路6节点（仓库拣货/订单复核/仓库发货/干线运输/末端派送/签收确认）"],
    ["监控订单池", f"订单窗口{WIN_START.isoformat()}~{WIN_END.isoformat()}（{WIN_DAYS}天）纳入节点监控的渠道履约订单"],
    ["监控基准时点", REPORT_DT.strftime("%Y-%m-%d %H:%M") + "（UTC+8，日报生成时点）"],
    ["监控性质", "订单×节点长表台账：按节点链推进记录计划/实际时点、滞留时长、超时与异常标记"],
    ["输出", "订单履约节点监控报告.xlsx（监控结论总览/节点超时判定复算/滞留时长统计/异常归因与告警关联/监控日报/统计与核验+监控说明数据底表）"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [26, 110])
sheet_table(wb, "节点链与口径", f"{ENTITY} · 履约节点链与核算口径", ["口径项", "规则", "说明"], [
    ["节点链", "仓库拣货→订单复核→仓库发货→干线运输→末端派送→签收确认", "6节点顺序固定，后节点实际进入=前节点实际完成"],
    ["计划完成时点", "下单时间+计划进仓3h+该单元各节点计划作业时长×1.42履约缓冲累计", "计划作业时长见附件02，单位小时；进仓与缓冲为履约计划口径"],
    ["滞留时长", "已完成节点=实际完成-实际进入；在途节点=基准时点-实际进入；待处理节点=基准时点-前一节点实际完成时点（首节点=基准-下单）", "单位小时，保留2位小数"],
    ["超时判定", "判定时点>计划完成时点即超时；判定时点=已完成取实际完成、未完成取基准时点", "超时标记1=超时，0=未超时"],
    ["滞留预警", "节点状态非已完成且滞留时长>该线路类型×节点阈值（附件05）", "滞留预警标记1=预警"],
    ["节点状态", "已完成/在途/待处理", "已完成=实际完成≤基准时点；在途=已进入未完成；待处理=未进入"],
    ["异常事件", "同一单元×节点×ISO周内超时记录≥3聚集为异常簇，簇内共用告警单与归因家族", "见附件04，异常标记1=纳入异常台账"],
    ["金额与精度", "本题无金额字段；时长保留2位小数，比率保留6位小数", "勾稽对象为计数与时长"],
    ["时区", "全部时点按北京时间（UTC+8）记录", "基准时点2026-11-02 09:00"]], [16, 56, 60])
sheet_table(wb, "阈值与判定标准", f"{ENTITY} · 预警阈值与结论判定", ["项目", "阈值/界值", "判定规则"], [
    ["节点超时率关注线", "单元×节点超时率>10%", "触发关注观察"],
    ["节点超时率预警线", "单元×节点超时率>18%", "触发预警调整"],
    ["节点超时率严重线", "单元×节点超时率>28%", "触发专项整改"],
    ["滞留预警", "未完成节点滞留>线路类型×节点阈值", "滞留预警标记=1；阈值表见附件05"],
    ["专项整改", "存在节点超时率>28%；或未闭环紧急告警≥1；或单元异常记录≥60", "结论最高档"],
    ["预警调整", "存在节点超时率>18%；或关注节点≥3；或未闭环告警≥4", "结论次高档"],
    ["关注观察", "存在节点超时率>10%且未达预警调整", "结论观察档"],
    ["正常运行", "不满足上述任一条件", "结论默认档"],
    ["告警级别", "紧急=簇≥8条或含滞留≥96h；重要=簇≥4条；一般=其余", "见附件04告警规则"],
    ["告警状态", "发生日距基准≥21天已闭环；≥7天处理中；<7天待复核", "状态随账龄滚动"],
    ["统计闭合", "订单数=已完成+在途+待处理；记录数=Σ各订单节点行；已到期+未到期=记录数；异常记录=附件04行数；归因合计=异常数", "所有勾稽差必须为0"]], [22, 56, 60])
wb.save(os.path.join(ATT, "附件01_履约监控任务书与口径规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "履约单元台账", f"{ENTITY} · 8个履约单元台账",
    ["单元代码", "单元名称", "区域", "线路类型", "启用日期", "计划拣货h", "计划复核h", "计划发货h",
     "计划干线h", "计划派送h", "计划签收h", "计划全链h", "日均订单基线"],
    [[u[0], u[1], u[2], u[3], "2025-06-01", u[4][0], u[4][1], u[4][2], u[4][3], u[4][4], u[4][5],
      round(sum(u[4]), 2), u[5]] for u in UNITS],
    [12, 22, 14, 10, 12, 11, 11, 11, 11, 11, 11, 11, 13],
    {j: NUM2 for j in range(6, 13)})
sheet_table(wb, "订单池主数据", f"{ENTITY} · 监控订单池主数据（{WIN_START.isoformat()}~{WIN_END.isoformat()}）",
    ["订单号", "履约单元", "下单时间", "渠道", "订单类型", "件数"],
    [[o["id"], o["unit"], o["t0"], o["channel"], o["otype"], o["items"]] for o in ORDERS],
    [12, 12, 18, 18, 14, 8], {3: DTF},
    ["下单时间为北京时间；件数为订单内商品件数；订单号全局唯一。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 单元与订单池口径", ["字段", "说明"], [
    ["线路类型", "国内=境内仓网干线；跨境=出境干线（小包/海运）；海外=海外仓本地干线"],
    ["计划节点时长", "各节点计划作业时长（小时）；计划完成时点=下单时间+计划进仓3h+累计作业时长×1.42履约缓冲"],
    ["订单类型", "预售订单/企业团购订单/跨境小包订单/大促活动订单/常规订单"],
    ["监控订单池", "订单窗口内全部纳入节点监控的渠道履约订单，不区分是否已完成"],
    ["渠道", "国内仓对应天猫/京东/抖音商城/品牌官网；跨境仓对应Amazon/TikTok Shop/MercadoLibre；海外仓对应当地平台与独立站"]],
    [18, 110])
wb.save(os.path.join(ATT, "附件02_履约单元与订单池台账.xlsx"))

# 附件03：订单履约节点台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "节点履约明细", f"{ENTITY} · 订单履约节点台账（订单×节点长表）",
    ["节点记录ID", "订单号", "履约单元", "订单类型", "下单日期", "节点序号", "节点名称",
     "计划完成时点", "实际进入时点", "实际完成时点", "节点状态", "滞留时长h", "超时标记",
     "滞留预警标记", "异常标记"],
    [[r["rid"], r["oid"], r["unit"], r["otype"], r["odate"], r["node_seq"], r["node_name"],
      r["plan_end"], r["entry"], r["exit"], r["status"], f2(r["dwell"]), r["overtime"],
      r["dwell_warn"], r["exc"]] for r in NROWS],
    [12, 12, 12, 14, 12, 9, 12, 18, 18, 18, 10, 11, 9, 11, 9],
    {5: "yyyy-mm-dd", 8: DTF, 9: DTF, 10: DTF, 12: NUM2, 13: INT, 14: INT, 15: INT},
    ["滞留时长h=截至基准时点或实际完成的节点滞留；超时/滞留预警/异常标记口径见附件01；"
     "实际进入/实际完成为空表示该节点尚未进入或未完成。"])
sheet_table(wb, "节点口径说明", f"{ENTITY} · 节点台账口径", ["字段", "口径", "说明"], [
    ["节点记录ID", "全局唯一", "NR-00001起顺序编号"],
    ["节点序号", "1~6", "对应节点链顺序：拣货/复核/发货/干线/派送/签收"],
    ["计划完成时点", "下单时间+计划进仓3h+该单元各节点计划作业时长×1.42履约缓冲累计", "绝对时点，判定超时的基准"],
    ["实际进入时点", "前一节点实际完成时点（首节点=下单+排队延迟）", "空=待处理未进入"],
    ["实际完成时点", "节点实际完成时点", "空=在途/待处理未完成"],
    ["节点状态", "已完成/在途/待处理", "已完成=实际完成≤基准时点2026-11-02 09:00"],
    ["滞留时长h", "完成=完成-进入；在途=基准-进入；待处理=基准-前节点完成(首节点=下单)", "小时，2位小数"],
    ["超时标记", "判定时点>计划完成时点", "1=超时；判定时点=完成取实际完成、未完成取基准时点"],
    ["滞留预警标记", "状态非已完成且滞留>线路类型×节点阈值", "阈值见附件05"],
    ["异常标记", "该记录纳入附件04异常告警台账", "1=异常记录；归因与告警见附件04按节点记录ID关联"]],
    [16, 40, 60])
wb.save(os.path.join(ATT, "附件03_订单履约节点台账.xlsx"))

# 附件04：履约异常与告警台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "异常告警明细", f"{ENTITY} · 履约异常与告警台账（{len(EXC)}条异常记录）",
    ["异常记录ID", "节点记录ID", "告警单号", "告警级别", "履约单元", "节点名称",
     "归因家族", "异常类型", "发生日期", "告警状态", "处置说明"],
    [[e["rid"], e["node_rid"], e["alert"], e["level"], e["unit"], e["node_name"],
      e["family"], e["etype"], e["date"], e["status"], e["note"]] for e in EXC],
    [12, 12, 12, 10, 12, 12, 12, 12, 12, 10, 80],
    {9: "yyyy-mm-dd"},
    ["异常簇=同一单元×节点×ISO周内超时记录≥3的聚集，簇内记录共用告警单号与归因家族；"
     "告警级别/状态/归因口径见下方规则表。"])
sheet_table(wb, "告警规则口径", f"{ENTITY} · 告警分级与归因口径", ["项目", "规则", "说明"], [
    ["异常簇判定", "同一履约单元×同一节点×同一ISO周 超时标记=1记录≥3条", "聚成一簇为一次异常事件"],
    ["告警级别-紧急", "簇内记录≥8条，或含滞留时长≥96h未完成记录", "需当日处置并升级"],
    ["告警级别-重要", "簇内记录≥4条（未达紧急）", "需48小时内处置"],
    ["告警级别-一般", "簇内记录3条", "常规跟踪"],
    ["告警状态-已闭环", "发生日期距基准时点≥21天", "处置完成归档"],
    ["告警状态-处理中", "发生日期距基准时点7~20天", "处置中"],
    ["告警状态-待复核", "发生日期距基准时点<7天", "待值守复核"],
    ["归因家族", "库存缺货/设备故障/人力不足/承运商延误/地址信息异常/系统故障/极端天气", "7类互斥，按节点权重归因"],
    ["异常类型", "超时完成=已完成但超时；滞留超时=在途且超时；待处理超时=未进入且超时", "按节点状态区分"],
    ["关联方式", "附件03节点记录ID=附件04节点记录ID", "一对一；同一告警可覆盖多条节点记录"]],
    [16, 56, 60])
wb.save(os.path.join(ATT, "附件04_履约异常与告警台账.xlsx"))

# 附件05：监控阈值与日报规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "预警阈值矩阵", f"{ENTITY} · 节点超时率预警阈值", ["预警级别", "触发条件", "处置动作"], [
    ["严重线", "单元×节点超时率>28%", "纳入专项整改，履约运营经理牵头"],
    ["预警线", "单元×节点超时率>18%", "预警调整，监控专员跟踪处置"],
    ["关注线", "单元×节点超时率>10%", "关注观察，纳入日报重点"],
    ["滞留预警", "未完成节点滞留>线路类型×节点阈值", "滞留预警标记=1，关联告警处置"]],
    [14, 56, 44])
sheet_table(wb, "滞留预警阈值表", f"{ENTITY} · 滞留预警阈值（小时，未完成节点滞留时长上限）",
    ["线路类型"] + [n[1] for n in NODES] + ["说明"],
    [[lt] + [DWELL_LIMIT[lt][nc] for nc, _ in NODES] +
     ["滞留时长超过对应阈值即滞留预警；已完成节点不判滞留预警"] for lt in ("国内", "跨境", "海外")],
    [12] + [12] * 6 + [46], {j: INT for j in range(2, 8)})
sheet_table(wb, "结论判定矩阵", f"{ENTITY} · 单元级最终结论判定矩阵（互斥，按优先级）", ["最终结论", "适用条件", "含义"], [
    ["专项整改", "存在节点超时率>28%；或未闭环紧急告警≥1；或单元异常记录≥60", "履约链严重失控，需升级处置"],
    ["预警调整", "存在节点超时率>18%；或关注节点(>10%)≥3个；或未闭环告警≥4条", "触发预警，需调整排产/承运资源"],
    ["关注观察", "存在节点超时率>10%且未达预警调整", "局部波动，纳入观察"],
    ["正常运行", "不满足上述任一条件", "节点运行正常"]],
    [14, 76, 44])
sheet_table(wb, "日报输出规范", f"{ENTITY} · 监控日报输出规范", ["项目", "口径", "说明"], [
    ["日报时点", "每日09:00（UTC+8）生成", "基准时点=2026-11-02 09:00"],
    ["日报粒度", "履约单元×节点（8×6=48行）+全网汇总", "当日快照口径"],
    ["在途单量", "节点状态=在途的订单数", "已进入未完成"],
    ["超时未完成", "在途/待处理且超时标记=1的订单数", "已到判定时点未完成"],
    ["当前滞留", "在途节点滞留时长合计（小时）", "截至基准时点"],
    ["滞留预警单量", "滞留预警标记=1的订单数", "未完成且滞留>阈值"],
    ["未闭环告警", "告警状态=处理中或待复核的告警数", "按单元×节点关联"],
    ["输出要求", "日报+节点超时判定复算+滞留统计+归因告警关联+统计核验", "交付物7表之一"]],
    [16, 56, 60])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合口径", ["项目", "口径", "闭合要求"], [
    ["订单覆盖", "订单池全部订单", "已完成+在途+待处理=订单总数"],
    ["节点记录", "每订单按到达节点数入账", "记录数=Σ各订单节点行数"],
    ["已到期判定", "计划完成时点≤基准时点", "已到期+未到期=记录数"],
    ["超时闭合", "超时=按时完成差集", "按时完成+超时完成=已完成记录数"],
    ["异常闭合", "异常记录=附件04明细行数", "节点台账异常标记=1计数=附件04行数"],
    ["告警闭合", "告警单号唯一标识异常簇", "告警汇总行数=去重告警单号数"],
    ["归因闭合", "7家族互斥归集", "归因家族合计=异常记录数"],
    ["日报闭合", "单元×节点48行", "日报行数=48；汇总=分项合计"],
    ["勾稽", "所有分项合计=合计，差异=0", "计数与时长勾稽差=0"]],
    [18, 52, 48])
wb.save(os.path.join(ATT, "附件05_监控阈值与日报规则矩阵.xlsx"))
print("attachments 03-05 saved; NROWS=", len(NROWS), "EXC=", len(EXC), "ALERTS=", len(ALERTS))

# ---------- deliverable ----------
N_ORD, N_NR, N_EX, N_AL = len(ORDERS), len(NROWS), len(EXC), len(ALERTS)
SER = float(to_excel(REPORT_DT))                     # 基准时点Excel序列值=46023.375
# 监控说明快照行位（公式引用的唯一事实源）
SN = "'监控说明'"
ORD_H, ORD_D0 = 6, 7                       # 订单池：表头6，数据7..6+N_ORD
ORD_D1 = 6 + N_ORD
NR_LBL, NR_H = ORD_D1 + 2, ORD_D1 + 3      # 节点台账标签/表头
NR_D0, NR_D1 = NR_H + 1, NR_H + N_NR
EX_LBL, EX_H = NR_D1 + 2, NR_D1 + 3        # 异常明细
EX_D0, EX_D1 = EX_H + 1, EX_H + N_EX
AL_LBL, AL_H = EX_D1 + 2, EX_D1 + 3        # 告警汇总
AL_D0, AL_D1 = AL_H + 1, AL_H + N_AL
# 快照列区间（1-based列字母）
OP = lambda col: f"{SN}!${col}${ORD_D0}:${col}${ORD_D1}"     # 订单池
ND = lambda col: f"{SN}!${col}${NR_D0}:${col}${NR_D1}"       # 节点台账
EC = lambda col: f"{SN}!${col}${EX_D0}:${col}${EX_D1}"       # 异常明细
AS = lambda col: f"{SN}!${col}${AL_D0}:${col}${AL_D1}"       # 告警汇总
# 节点台账列：A rid B oid C unit D otype E odate F node_seq G node_name H plan_end
#             I entry J exit K status L dwell M overtime N dwell_warn O exc
# 异常明细列：A exc_id B node_rid C alert D level E unit F node_name G family H etype I date J status K note
# 告警汇总列：A id B level C status D unit E node F family G date H size

# 全局汇总量（Python实算，供断言与golden）
G = dict(
    orders=N_ORD, node_rows=N_NR,
    done_orders=sum(1 for r in NROWS if r["node"] == "N6" and r["status"] == "已完成"),
    transit_orders=sum(1 for r in NROWS if r["status"] == "在途"),
    pending_orders=sum(1 for r in NROWS if r["status"] == "待处理"),
    due=sum(1 for r in NROWS if r["plan_end"] <= REPORT_DT),
    overtime=sum(r["overtime"] for r in NROWS),
    ontime_done=sum(1 for r in NROWS if r["status"] == "已完成" and r["overtime"] == 0),
    late_done=sum(1 for r in NROWS if r["status"] == "已完成" and r["overtime"] == 1),
    transit_ot=sum(1 for r in NROWS if r["status"] == "在途" and r["overtime"] == 1),
    pending_ot=sum(1 for r in NROWS if r["status"] == "待处理" and r["overtime"] == 1),
    dwell_warn=sum(r["dwell_warn"] for r in NROWS),
    exc=N_EX, alerts=N_AL,
    transit_dwell=sum(r["dwell"] for r in NROWS if r["status"] == "在途"),
    pending_dwell=sum(r["dwell"] for r in NROWS if r["status"] == "待处理"),
    transit_max=max([r["dwell"] for r in NROWS if r["status"] == "在途"] or [0.0]),
)
G["ot_rate"] = G["overtime"] / G["due"]
G["undone_orders"] = G["transit_orders"] + G["pending_orders"]
assert G["done_orders"] + G["undone_orders"] == N_ORD
assert G["ontime_done"] + G["late_done"] == sum(1 for r in NROWS if r["status"] == "已完成")
assert G["due"] + sum(1 for r in NROWS if r["plan_end"] > REPORT_DT) == N_NR
print("G:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in G.items()})

# ---------- 监控结论总览 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "监控结论总览"
ws.cell(1, 1, f"{ENTITY} · 订单履约节点监控报告").font = TF; ws.merge_cells("A1:D1")
params = [
    (3, "报告基准时点", REPORT_DT, DTF), (4, "订单窗口起", datetime.combine(WIN_START, datetime.min.time()), DTF),
    (5, "订单窗口止", datetime.combine(WIN_END, datetime.min.time()), DTF), (6, "订单窗口天数", WIN_DAYS, INT),
    (7, "节点超时率关注线", 0.10, PCT6), (8, "节点超时率预警线", 0.18, PCT6),
    (9, "节点超时率严重线", 0.28, PCT6), (10, "滞留预警阈值", "见附件05线路类型×节点表", None),
    (11, "结论优先级", "专项整改→预警调整→关注观察→正常运行", None),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
R = "'节点超时判定复算'"; T = "'滞留时长统计'"; AL = "'异常归因与告警关联'"; RP = "'监控日报'"
for j, h in enumerate(["模块", "结果", "依据"], 1): put(ws, 14, j, h, bold=True, fill=HDR)
metrics = [
    ["监控单元数", ("=" + "+".join(f'IF(COUNTIFS({R}!$A$4:$A$51,"{u[0]}")>0,1,0)' for u in UNITS), 8),
     "8个履约单元全覆盖"],
    ["监控订单数", (f"=COUNTA({OP('B')})", N_ORD), "订单池全量"],
    ["节点记录数", (f"=COUNTA({ND('A')})", N_NR), "订单×节点长表"],
    ["已完成订单数", (f'=COUNTIFS({ND("F")},6,{ND("K")},"已完成")', G["done_orders"]), "末节点N6已完成"],
    ["在途订单数", (f'=COUNTIFS({ND("K")},"在途")', G["transit_orders"]), "当前节点在途"],
    ["待处理订单数", (f'=COUNTIFS({ND("K")},"待处理")', G["pending_orders"]), "当前节点待处理"],
    ["订单闭合差", (f"=B18+B19+B20-COUNTA({OP('B')})", 0), "已完成+在途+待处理-订单总数=0"],
    ["已到期记录数", (f'=COUNTIFS({ND("H")},"<={SER}")', G["due"]), "计划完成时点≤基准时点"],
    ["未到期记录数", (f"=B17-B22", N_NR - G["due"]), "记录数-已到期"],
    ["超时记录数", (f"=COUNTIFS({ND('M')},1)", G["overtime"]), "超时标记=1"],
    ["整体超时率", (f"=B24/B22", G["ot_rate"]), "超时/已到期"],
    ["按时完成记录数", (f'=COUNTIFS({ND("K")},"已完成",{ND("M")},0)', G["ontime_done"]), "已完成且未超时"],
    ["超时完成记录数", (f'=COUNTIFS({ND("K")},"已完成",{ND("M")},1)', G["late_done"]), "已完成但超时"],
    ["在途超时记录数", (f'=COUNTIFS({ND("K")},"在途",{ND("M")},1)', G["transit_ot"]), "在途且超时"],
    ["待处理超时记录数", (f'=COUNTIFS({ND("K")},"待处理",{ND("M")},1)', G["pending_ot"]), "待处理且超时"],
    ["滞留预警记录数", (f"=COUNTIFS({ND('N')},1)", G["dwell_warn"]), "滞留预警标记=1"],
    ["当前在途滞留合计h", (f'=SUMIFS({ND("L")},{ND("K")},"在途")+SUMIFS({ND("L")},{ND("K")},"待处理")',
                          G["transit_dwell"] + G["pending_dwell"]), "在途+待处理滞留时长合计"],
    ["当前在途滞留最大h", (f'=MAX(MAXIFS({ND("L")},{ND("K")},"在途"),MAXIFS({ND("L")},{ND("K")},"待处理"))',
                          max(G["transit_max"], max([r["dwell"] for r in NROWS if r["status"] == "待处理"] or [0.0]))),
     "在途/待处理滞留时长最大值"],
    ["异常记录数", (f"=COUNTIFS({ND('O')},1)", N_EX), "异常标记=1=附件04行数"],
    ["告警总数", (f"=COUNTA({AS('A')})", N_AL), "告警汇总行数"],
    ["紧急告警数", (f'=COUNTIF({AS("B")},"紧急")', cnt_level["紧急"]), "告警级别分布"],
    ["重要告警数", (f'=COUNTIF({AS("B")},"重要")', cnt_level["重要"]), "告警级别分布"],
    ["一般告警数", (f'=COUNTIF({AS("B")},"一般")', cnt_level["一般"]), "告警级别分布"],
    ["未闭环告警数", (f'=COUNTIF({AS("C")},"处理中")+COUNTIF({AS("C")},"待复核")',
                            sum(cnt_status[s] for s in ("处理中", "待复核"))), "处理中+待复核"],
    ["归因家族数", ("=7", 7), "7类互斥归因"],
]
for i, row in enumerate(metrics, 15):
    for j, v in enumerate(row, 1):
        fmt = PCT6 if (j == 2 and i == 25) else (NUM2 if (j == 2 and i in (31, 32)) else (INT if j == 2 else None))
        put(ws, i, j, v, fmt=fmt)
# 单元结论判定块（E-M列，与指标表并列）
for j, h in enumerate(["单元", "单元名称", "严重节点数", "预警节点数", "关注节点数", "异常记录数",
                       "未闭环告警数", "紧急未闭环告警数", "最终结论"], 5):
    put(ws, 14, j, h, bold=True, fill=HDR)
for i, u in enumerate(UNITS, 15):
    uc = u[0]; s = UNIT_SUM[uc]
    put(ws, i, 5, uc); put(ws, i, 6, u[1])
    put(ws, i, 7, (f'=COUNTIFS({R}!$A$4:$A$51,$E{i},{R}!$L$4:$L$51,">0.28")', s["severe_nodes"]), fmt=INT)
    put(ws, i, 8, (f'=COUNTIFS({R}!$A$4:$A$51,$E{i},{R}!$L$4:$L$51,">0.18")', s["warn_nodes"]), fmt=INT)
    put(ws, i, 9, (f'=COUNTIFS({R}!$A$4:$A$51,$E{i},{R}!$L$4:$L$51,">0.10")', s["watch_nodes"]), fmt=INT)
    put(ws, i, 10, (f'=COUNTIFS({ND("C")},$E{i},{ND("O")},1)', s["exc"]), fmt=INT)
    put(ws, i, 11, (f'=COUNTIFS({AS("D")},$E{i},{AS("C")},"<>已闭环")', s["open_alerts"]), fmt=INT)
    put(ws, i, 12, (f'=COUNTIFS({AS("D")},$E{i},{AS("B")},"紧急",{AS("C")},"<>已闭环")', s["urgent_open"]), fmt=INT)
    put(ws, i, 13, (f'=IF(OR(G{i}>=1,L{i}>=1,J{i}>=60),"专项整改",IF(OR(H{i}>=1,I{i}>=3,K{i}>=4),'
                    f'"预警调整",IF(I{i}>=1,"关注观察","正常运行")))', s["conclusion"]))
put(ws, 14, 5, "结论分布", bold=True)
for i, (g, c) in enumerate([("专项整改", CNT_CONCL["专项整改"]), ("预警调整", CNT_CONCL["预警调整"]),
                            ("关注观察", CNT_CONCL["关注观察"]), ("正常运行", CNT_CONCL["正常运行"])], 24):
    put(ws, i, 5, g); put(ws, i, 6, (f'=COUNTIF($M$15:$M$22,"{g}")', c), fmt=INT)
put(ws, 28, 5, "结论合计", bold=True)
put(ws, 28, 6, ("=SUM(F24:F27)", 8), fmt=INT)
autowidth(ws, [26, 20, 56, 3, 12, 20, 11, 11, 11, 10, 12, 14, 14]); wrap_all(ws, 1)

# ---------- 节点超时判定复算（8单元×6节点=48行） ----------
UNIT_NODE = [(u[0], n[0], n[1], u[1]) for u in UNITS for n in NODES]
rates48 = [AGG[(u, n)]["rate"] for u, n, _, _ in UNIT_NODE]
RATES_MEAN = sum(rates48) / len(rates48)
RATES_SD = (sum((x - RATES_MEAN) ** 2 for x in rates48) / (len(rates48) - 1)) ** 0.5
ws = wb.create_sheet("节点超时判定复算")
ph = ["履约单元", "节点", "记录数", "按时完成数", "超时完成数", "在途数", "待处理数",
      "在途超时数", "待处理超时数", "超时合计", "已到期数", "超时率", "当前在途单量",
      "滞留预警数", "异常数", "关联告警数"]
ws.cell(1, 1, f"{ENTITY} · 节点超时判定复算（单元×节点，基准时点{REPORT_DT:%Y-%m-%d %H:%M}）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, (uc, nc, nn, uname) in enumerate(UNIT_NODE):
    row = 4 + i; a = AGG[(uc, nc)]
    vals = [uc, nn,
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row})", a["total"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"已完成",{ND("M")},0)', a["ontime"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"已完成",{ND("M")},1)', a["late"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途")', a["transit"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理")', a["pending"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途",{ND("M")},1)', a["transit_ot"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理",{ND("M")},1)', a["pending_ot"]),
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row},{ND('M')},1)", a["overtime"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("H")},"<={SER}")', a["due"]),
        (f"=J{row}/MAX(K{row},1)", a["rate"]),
        (f"=F{row}+G{row}", a["transit"] + a["pending"]),
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row},{ND('N')},1)", a["dwell_warn"]),
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row},{ND('O')},1)", a["exc"]),
        (f"=COUNTIFS({AS('D')},$A{row},{AS('E')},$B{row})", len(a["alert_ids"]))]
    fmts = {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: PCT6,
            13: INT, 14: INT, 15: INT, 16: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 53, 1, "校验汇总", bold=True); ws.merge_cells("A53:F53")
for j, h in enumerate(["校验项", "公式结果", "期望值", "说明"], 1): put(ws, 54, j, h, bold=True, fill=HDR)
vchecks = [
    ("复算行数", ("=COUNTA(A4:A51)", 48), 48, "8单元×6节点"),
    ("超时合计", ("=SUM(J4:J51)", G["overtime"]), G["overtime"], "超时记录数"),
    ("已到期合计", ("=SUM(K4:K51)", G["due"]), G["due"], "计划完成≤基准时点"),
    ("超时率均值", ("=AVERAGE(L4:L51)", RATES_MEAN), RATES_MEAN, "48格均值"),
    ("超时率样本标准差", ("=_xlfn.STDEV.S(L4:L51)", RATES_SD), RATES_SD, "样本标准差"),
    ("超时率最高", ("=MAX(L4:L51)", max(rates48)), max(rates48), "最高节点超时率"),
    ("超时率最低", ("=MIN(L4:L51)", min(rates48)), min(rates48), "最低节点超时率"),
    ("严重节点数", ('=COUNTIF(L4:L51,">0.28")', sum(1 for x in rates48 if x > 0.28)),
     sum(1 for x in rates48 if x > 0.28), "超时率>28%"),
    ("预警节点数", ('=COUNTIF(L4:L51,">0.18")', sum(1 for x in rates48 if x > 0.18)),
     sum(1 for x in rates48 if x > 0.18), "超时率>18%"),
    ("关注节点数", ('=COUNTIF(L4:L51,">0.10")', sum(1 for x in rates48 if x > 0.10)),
     sum(1 for x in rates48 if x > 0.10), "超时率>10%"),
]
for i, (name, (fml, exp), exp2, note) in enumerate(vchecks, 55):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp), fmt=PCT6 if "率" in name and ("均值" in name or "标准差" in name or "最高" in name or "最低" in name) else INT)
    put(ws, i, 3, exp2, fmt=PCT6 if "率" in name and ("均值" in name or "标准差" in name or "最高" in name or "最低" in name) else INT)
    put(ws, i, 4, note)
autowidth(ws, [12, 12, 10, 11, 11, 9, 10, 10, 12, 10, 10, 11, 12, 11, 9, 11]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 滞留时长统计（8单元×6节点=48行） ----------
ws = wb.create_sheet("滞留时长统计")
ph = ["履约单元", "节点", "滞留样本数", "滞留合计h", "平均滞留h", "未完成滞留合计h",
      "未完成单量", "未完成最大滞留h", "滞留预警数"]
ws.cell(1, 1, f"{ENTITY} · 滞留时长统计（单元×节点，小时）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, (uc, nc, nn, uname) in enumerate(UNIT_NODE):
    row = 4 + i; a = AGG[(uc, nc)]
    vals = [uc, nn,
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row})", a["total"]),
        (f"=SUMIFS({ND('L')},{ND('C')},$A{row},{ND('G')},$B{row})", a["dwell_sum"]),
        (f"=D{row}/MAX(C{row},1)", a["dwell_sum"] / a["total"] if a["total"] else 0),
        (f'=SUMIFS({ND("L")},{ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途")'
         f'+SUMIFS({ND("L")},{ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理")', a["transit_dwell"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途")'
         f'+COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理")', a["transit"] + a["pending"]),
        (f'=MAX(MAXIFS({ND("L")},{ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途"),'
         f'MAXIFS({ND("L")},{ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理"))',
         max([r["dwell"] for r in IDX[(uc, nc)] if r["status"] in ("在途", "待处理")] or [0.0])),
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row},{ND('N')},1)", a["dwell_warn"])]
    fmts = {3: INT, 4: NUM2, 5: NUM2, 6: NUM2, 7: INT, 8: NUM2, 9: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 53, 1, "校验汇总", bold=True); ws.merge_cells("A53:D53")
for j, h in enumerate(["校验项", "公式结果", "期望值", "说明"], 1): put(ws, 54, j, h, bold=True, fill=HDR)
tv = [
    ("统计行数", ("=COUNTA(A4:A51)", 48), 48, "8单元×6节点"),
    ("滞留合计", ("=SUM(D4:D51)", sum(a["dwell_sum"] for a in AGG.values())), sum(a["dwell_sum"] for a in AGG.values()), "全部节点滞留合计h"),
    ("在途滞留合计", ("=SUM(F4:F51)", G["transit_dwell"] + G["pending_dwell"]), G["transit_dwell"] + G["pending_dwell"], "在途+待处理滞留合计h"),
    ("滞留预警合计", ("=SUM(I4:I51)", G["dwell_warn"]), G["dwell_warn"], "滞留预警标记=1"),
    ("当前在途单量合计", ("=SUM(G4:G51)", G["undone_orders"]), G["undone_orders"], "在途+待处理订单数"),
]
for i, (name, (fml, exp), exp2, note) in enumerate(tv, 55):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp), fmt=NUM2 if "h" in name or "合计h" in name else INT)
    put(ws, i, 3, exp2, fmt=NUM2 if "h" in name or "合计h" in name else INT); put(ws, i, 4, note)
autowidth(ws, [12, 12, 11, 12, 11, 14, 12, 13, 11]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 监控说明（附件数据快照，公式唯一事实源） ----------
ws = wb.create_sheet("监控说明")
ws.cell(1, 1, f"{ENTITY} · 监控数据快照（与附件01-04同口径，供报告公式引用）").font = TF
ws.merge_cells("A1:O1")
# 订单池（表头行6，数据7起）
put(ws, 5, 1, "订单池", bold=True)
for j, h in enumerate(["序号", "订单号", "履约单元", "下单时间", "渠道", "订单类型", "件数", "线路类型"], 1):
    put(ws, ORD_H, j, h, bold=True, fill=HDR)
for i, o in enumerate(ORDERS):
    row = ORD_D0 + i
    put(ws, row, 1, i + 1, fmt=INT); put(ws, row, 2, o["id"]); put(ws, row, 3, o["unit"])
    put(ws, row, 4, o["t0"], fmt=DTF); put(ws, row, 5, o["channel"]); put(ws, row, 6, o["otype"])
    put(ws, row, 7, o["items"], fmt=INT); put(ws, row, 8, o["line"])
# 节点台账（标签NR_LBL、表头NR_H、数据NR_D0起）
put(ws, NR_LBL, 1, "订单履约节点台账", bold=True)
for j, h in enumerate(["节点记录ID", "订单号", "履约单元", "订单类型", "下单日期", "节点序号",
                       "节点名称", "计划完成时点", "实际进入时点", "实际完成时点", "节点状态",
                       "滞留时长h", "超时标记", "滞留预警标记", "异常标记"], 1):
    put(ws, NR_H, j, h, bold=True, fill=HDR)
ws.row_dimensions[NR_H].height = 30
for i, r in enumerate(NROWS):
    row = NR_D0 + i
    put(ws, row, 1, r["rid"]); put(ws, row, 2, r["oid"]); put(ws, row, 3, r["unit"])
    put(ws, row, 4, r["otype"]); put(ws, row, 5, r["odate"], fmt="yyyy-mm-dd")
    put(ws, row, 6, r["node_seq"], fmt=INT); put(ws, row, 7, r["node_name"])
    put(ws, row, 8, r["plan_end"], fmt=DTF)
    if r["entry"] is not None: put(ws, row, 9, r["entry"], fmt=DTF)
    if r["exit"] is not None: put(ws, row, 10, r["exit"], fmt=DTF)
    put(ws, row, 11, r["status"]); put(ws, row, 12, r["dwell"], fmt=NUM2)
    put(ws, row, 13, r["overtime"], fmt=INT); put(ws, row, 14, r["dwell_warn"], fmt=INT)
    put(ws, row, 15, r["exc"], fmt=INT)
# 异常明细（标签EX_LBL、表头EX_H、数据EX_D0起）
put(ws, EX_LBL, 1, "履约异常明细", bold=True)
for j, h in enumerate(["异常记录ID", "节点记录ID", "告警单号", "告警级别", "履约单元", "节点名称",
                       "归因家族", "异常类型", "发生日期", "告警状态", "处置说明"], 1):
    put(ws, EX_H, j, h, bold=True, fill=HDR)
for i, e in enumerate(EXC):
    row = EX_D0 + i
    for j, v in enumerate([e["rid"], e["node_rid"], e["alert"], e["level"], e["unit"],
                           e["node_name"], e["family"], e["etype"], e["date"], e["status"], e["note"]], 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 9 else None)
# 告警汇总（标签AL_LBL、表头AL_H、数据AL_D0起）
put(ws, AL_LBL, 1, "履约告警汇总", bold=True)
for j, h in enumerate(["告警单号", "告警级别", "告警状态", "履约单元", "节点名称", "归因家族", "发生日期", "簇规模"], 1):
    put(ws, AL_H, j, h, bold=True, fill=HDR)
for i, a in enumerate(ALERTS):
    row = AL_D0 + i
    put(ws, row, 1, a["id"]); put(ws, row, 2, a["level"]); put(ws, row, 3, a["status"])
    put(ws, row, 4, a["unit"]); put(ws, row, 5, NODE_NAME[a["node"]]); put(ws, row, 6, a["family"])
    put(ws, row, 7, a["date"], fmt="yyyy-mm-dd"); put(ws, row, 8, a["size"], fmt=INT)
autowidth(ws, [13, 13, 12, 12, 18, 14, 10, 18, 18, 18, 10, 12, 10, 12, 10]); ws.freeze_panes = "A7"

# ---------- 异常归因与告警关联 ----------
FAM = {f: dict(exc=sum(1 for e in EXC if e["family"] == f),
               alerts=[a for a in ALERTS if a["family"] == f]) for f in FAMILIES}
ws = wb.create_sheet("异常归因与告警关联")
ws.cell(1, 1, f"{ENTITY} · 异常归因与告警关联（基准时点{REPORT_DT:%Y-%m-%d %H:%M}）").font = TF
ws.merge_cells("A1:J1")
for j, h in enumerate(["归因家族", "异常记录数", "告警数", "紧急告警数", "未闭环告警数",
                       "平均簇规模", "涉及单元数", "涉及节点数"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, f in enumerate(FAMILIES):
    row = 4 + i; fa = FAM[f]["alerts"]
    units_hit = len({a["unit"] for a in fa}); nodes_hit = len({a["node"] for a in fa})
    avg_size = sum(a["size"] for a in fa) / len(fa)
    g_f = "+".join(f'IF(COUNTIFS({AS("F")},$A{row},{AS("D")},"{u[0]}")>0,1,0)' for u in UNITS)
    h_f = "+".join(f'IF(COUNTIFS({AS("F")},$A{row},{AS("E")},"{n[1]}")>0,1,0)' for n in NODES)
    put(ws, row, 1, f)
    put(ws, row, 2, (f"=COUNTIFS({EC('G')},$A{row})", FAM[f]["exc"]), fmt=INT)
    put(ws, row, 3, (f"=COUNTIFS({AS('F')},$A{row})", len(fa)), fmt=INT)
    put(ws, row, 4, (f'=COUNTIFS({AS("F")},$A{row},{AS("B")},"紧急")', sum(1 for a in fa if a["level"] == "紧急")), fmt=INT)
    put(ws, row, 5, (f'=COUNTIFS({AS("F")},$A{row},{AS("C")},"<>已闭环")', sum(1 for a in fa if a["status"] != "已闭环")), fmt=INT)
    put(ws, row, 6, (f"=AVERAGEIFS({AS('H')},{AS('F')},$A{row})", avg_size), fmt=NUM2)
    put(ws, row, 7, ("=" + g_f, units_hit), fmt=INT)
    put(ws, row, 8, ("=" + h_f, nodes_hit), fmt=INT)
put(ws, 12, 1, "告警清单", bold=True)
for j, h in enumerate(["告警单号", "告警级别", "告警状态", "履约单元", "节点名称", "归因家族",
                       "发生日期", "簇规模", "关联异常数"], 1):
    put(ws, 13, j, h, bold=True, fill=HDR)
for i, a in enumerate(ALERTS):
    row = 14 + i
    put(ws, row, 1, a["id"]); put(ws, row, 2, a["level"]); put(ws, row, 3, a["status"])
    put(ws, row, 4, a["unit"]); put(ws, row, 5, NODE_NAME[a["node"]]); put(ws, row, 6, a["family"])
    put(ws, row, 7, a["date"], fmt="yyyy-mm-dd"); put(ws, row, 8, a["size"], fmt=INT)
    put(ws, row, 9, (f"=COUNTIFS({EC('C')},$A{row})", len(EXC_BY_ALERT[a["id"]])), fmt=INT)
autowidth(ws, [13, 13, 10, 10, 12, 12, 12, 10, 11]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 监控日报（单元×节点48行+全网汇总） ----------
ws = wb.create_sheet("监控日报")
ws.cell(1, 1, f"{ENTITY} · 订单履约节点监控日报（基准时点{REPORT_DT:%Y-%m-%d %H:%M}，"
                 f"粒度=履约单元×节点）").font = TF
ws.merge_cells("A1:I1")
for j, h in enumerate(["履约单元", "节点", "在途单量", "超时未完成", "在途滞留合计h",
                       "滞留预警单量", "未闭环告警数", "节点超时率", "节点级别"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, (uc, nc, nn, uname) in enumerate(UNIT_NODE):
    row = 4 + i; a = AGG[(uc, nc)]
    open_n = sum(1 for x in ALERTS if x["unit"] == uc and NODE_NAME[x["node"]] == nn and x["status"] != "已闭环")
    vals = [uc, nn,
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途")', a["transit"]),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途",{ND("M")},1)'
         f'+COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"待处理",{ND("M")},1)',
         a["transit_ot"] + a["pending_ot"]),
        (f'=SUMIFS({ND("L")},{ND("C")},$A{row},{ND("G")},$B{row},{ND("K")},"在途")',
         sum(r["dwell"] for r in IDX[(uc, nc)] if r["status"] == "在途")),
        (f"=COUNTIFS({ND('C')},$A{row},{ND('G')},$B{row},{ND('N')},1)", a["dwell_warn"]),
        (f'=COUNTIFS({AS("D")},$A{row},{AS("E")},$B{row},{AS("C")},"<>已闭环")', open_n),
        (f'=COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("M")},1)/MAX(COUNTIFS({ND("C")},$A{row},{ND("G")},$B{row},{ND("H")},"<={SER}"),1)', a["rate"]),
        (f'=IF(H{row}>0.28,"严重",IF(H{row}>0.18,"预警",IF(H{row}>0.10,"关注","正常")))',
         "严重" if a["rate"] > 0.28 else ("预警" if a["rate"] > 0.18 else ("关注" if a["rate"] > 0.10 else "正常")))]
    fmts = {3: INT, 4: INT, 5: NUM2, 6: INT, 7: INT, 8: PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 54, 1, "全网汇总", bold=True); ws.merge_cells("A54:B54")
for j, h in enumerate(["指标", "全网合计"], 1): put(ws, 55, j, h, bold=True, fill=HDR)
open_all = sum(1 for x in ALERTS if x["status"] != "已闭环")
summary = [
    ("在途订单数", ("=SUM(C4:C51)", G["transit_orders"]), INT),
    ("超时未完成订单数", ("=SUM(D4:D51)", G["transit_ot"] + G["pending_ot"]), INT),
    ("在途滞留合计h", ("=SUM(E4:E51)", G["transit_dwell"]), NUM2),
    ("滞留预警单量", ("=SUM(F4:F51)", G["dwell_warn"]), INT),
    ("未闭环告警数", ("=SUM(G4:G51)", open_all), INT),
    ("整体超时率", (f'=COUNTIFS({ND("M")},1)/MAX(COUNTIFS({ND("H")},"<={SER}"),1)', G["ot_rate"]), PCT6),
    ("专项整改单元数", ("=COUNTIF('监控结论总览'!$M$15:$M$22,\"专项整改\")", CNT_CONCL["专项整改"]), INT),
]
for i, (name, (fml, exp), fmt) in enumerate(summary, 56):
    put(ws, i, 1, name, bold=True); put(ws, i, 2, (fml, exp), fmt=fmt)
autowidth(ws, [12, 12, 10, 12, 14, 12, 12, 11, 10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 统计与核验 ----------
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合核验（差异列应全为0）").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "差异", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
done_rec = sum(1 for r in NROWS if r["status"] == "已完成")
fam_sum_f = "+".join(f'COUNTIFS({EC("G")},"{f}")' for f in FAMILIES)
checks = [
    ("订单覆盖闭合", f'=COUNTIFS({ND("F")},6,{ND("K")},"已完成")+COUNTIFS({ND("K")},"在途")+COUNTIFS({ND("K")},"待处理")', N_ORD, N_ORD, "已完成订单+在途+待处理=订单总数"),
    ("节点记录数", f"=COUNTA({ND('A')})", N_NR, N_NR, "节点台账行数"),
    ("到期闭合", f'=COUNTIFS({ND("H")},"<={SER}")+COUNTIFS({ND("H")},">{SER}")', N_NR, N_NR, "已到期+未到期=记录数"),
    ("已完成记录闭合", f'=COUNTIFS({ND("K")},"已完成",{ND("M")},0)+COUNTIFS({ND("K")},"已完成",{ND("M")},1)', done_rec, done_rec, "按时完成+超时完成=已完成记录"),
    ("超时闭合", f'=COUNTIFS({ND("K")},"已完成",{ND("M")},1)+COUNTIFS({ND("K")},"在途",{ND("M")},1)+COUNTIFS({ND("K")},"待处理",{ND("M")},1)', G["overtime"], G["overtime"], "超时完成+在途超时+待处理超时=超时记录"),
    ("滞留预警闭合", f"=COUNTIFS({ND('N')},1)", G["dwell_warn"], G["dwell_warn"], "滞留预警标记=1计数"),
    ("异常闭合-节点侧", f"=COUNTIFS({ND('O')},1)", N_EX, N_EX, "节点台账异常标记=1"),
    ("异常闭合-明细侧", f"=COUNTA({EC('A')})", N_EX, N_EX, "附件04异常明细行数"),
    ("告警闭合", f"=COUNTA({AS('A')})", N_AL, N_AL, "告警汇总行数=告警单数"),
    ("归因闭合", f"={fam_sum_f}", N_EX, N_EX, "7家族互斥归集=异常记录数"),
    ("日报行数闭合", f"=COUNTA({RP}!A4:A51)", 48, 48, "日报单元×节点48行"),
    ("复算行数闭合", f"=COUNTA({R}!A4:A51)", 48, 48, "复算单元×节点48行"),
    ("滞留统计行数闭合", f"=COUNTA({T}!A4:A51)", 48, 48, "滞留统计单元×节点48行"),
    ("滞留时长勾稽", f"=ROUND(SUM({ND('L')}),2)", xl_round(sum(r['dwell'] for r in NROWS), 2), xl_round(sum(r['dwell'] for r in NROWS), 2), "全部节点滞留时长合计h"),
]
for i, (name, fml, exp_b, exp_c, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp_b), fmt=NUM2 if "时长" in name else INT)
    put(ws, i, 3, exp_c, fmt=NUM2 if "时长" in name else INT)
    put(ws, i, 4, (f"=B{i}-C{i}", 0 if "时长" not in name else 0.0), fmt=NUM2 if "时长" in name else INT)
    put(ws, i, 5, note)
autowidth(ws, [20, 14, 12, 10, 50]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 公式语义独立验算 + OOXML缓存 + 落盘 ----------
if os.environ.get("GEN_ONLY"):
    print("GEN_ONLY:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in G.items()})
    print("pending_rows=", sum(1 for r in NROWS if r["status"] == "待处理"),
          "transit_rows=", sum(1 for r in NROWS if r["status"] == "在途"),
          "dwell_warn=", G["dwell_warn"], "exc=", N_EX, "alerts=", N_AL,
          "levels=", dict(cnt_level), "concl=", dict(CNT_CONCL))
    from collections import Counter as _C
    print("unfinished by node:", dict(_C((r["node"], r["status"]) for r in NROWS if r["status"] != "已完成")))
    print("dwell_warn rows:", [(r["rid"], r["oid"], r["unit"], r["node"], r["line"], r["status"],
          r["dwell"], DWELL_LIMIT[r["line"]][r["node"]]) for r in NROWS if r["dwell_warn"] == 1])
    print("ot by node:", dict(_C(r["node"] for r in NROWS if r["overtime"] == 1)))
    for u in UNITS:
        s = UNIT_SUM[u[0]]
        print(u[0], "rate=%.4f" % s["rate"], "exc=", s["exc"], "open=", s["open_alerts"],
              "urgent=", s["urgent_open"], "watch/warn/severe=", s["watch_nodes"], s["warn_nodes"],
              s["severe_nodes"], "->", s["conclusion"])
    raise SystemExit
max_err = validate_formula_semantics(wb)
DEL_PATH = os.path.join(DEL, "订单履约节点监控报告.xlsx")
save_cached(wb, DEL_PATH)
print("deliverable saved:", DEL_PATH, "sheets:", wb.sheetnames, "max_err=", max_err)

stats = {
    "tid": TID, "entity": ENTITY, "report_dt": REPORT_DT.isoformat(sep=" "),
    "win": [WIN_START.isoformat(), WIN_END.isoformat()], "win_days": WIN_DAYS,
    "orders": N_ORD, "node_rows": N_NR, "exc": N_EX, "alerts": N_AL,
    "done_orders": G["done_orders"], "transit_orders": G["transit_orders"],
    "pending_orders": G["pending_orders"], "due": G["due"], "undue": N_NR - G["due"],
    "overtime": G["overtime"], "ot_rate": G["ot_rate"],
    "ontime_done": G["ontime_done"], "late_done": G["late_done"],
    "transit_ot": G["transit_ot"], "pending_ot": G["pending_ot"],
    "dwell_warn": G["dwell_warn"], "transit_dwell": G["transit_dwell"],
    "pending_dwell": G["pending_dwell"], "transit_max": G["transit_max"],
    "alert_levels": dict(cnt_level), "alert_status": dict(cnt_status),
    "families": dict(cnt_fam), "unit_conclusions": dict(CNT_CONCL),
    "unit_summary": {u[0]: {k: (round(v, 6) if isinstance(v, float) else v) for k, v in UNIT_SUM[u[0]].items()}
                     for u in UNITS},
    "severe_nodes": sum(1 for x in rates48 if x > 0.28),
    "warn_nodes": sum(1 for x in rates48 if x > 0.18),
    "watch_nodes": sum(1 for x in rates48 if x > 0.10),
    "rates_mean": RATES_MEAN, "rates_sd": RATES_SD,
    "max_rate": max(rates48), "min_rate": min(rates48),
    "formula_max_err": max_err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=2)
print("stats.json written")

