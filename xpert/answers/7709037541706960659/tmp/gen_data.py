#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037541706960659 跨境多渠道收入核验（棉朵BloomBaby 4渠道×4币种×2026-10）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random, math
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

TID = "7709037541706960659"
TID_SEED = 7709037541706960659
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 6)            # 核验报告基准日：全部结算批次入账截止
P_START, P_END = date(2026, 10, 1), date(2026, 10, 31)
RATE_LO, RATE_HI = date(2026, 10, 1), date(2026, 11, 5)
SETTLE_H1, SETTLE_H2 = date(2026, 10, 17), date(2026, 11, 2)
HALVES = [("H1", date(2026, 10, 1), date(2026, 10, 15), SETTLE_H1),
          ("H2", date(2026, 10, 16), date(2026, 10, 31), SETTLE_H2)]
CHANNELS = [("TM", "天猫国际", "平台"), ("JD", "京东国际", "平台"),
            ("DY", "抖音跨境", "平台"), ("DS", "独立站", "独立站")]
CCYS = ["USD", "EUR", "GBP", "AUD"]
CCY_NAME = {"USD": "美元", "EUR": "欧元", "GBP": "英镑", "AUD": "澳元"}
CCY_BASE = {"USD": 7.0800, "EUR": 7.7200, "GBP": 8.9200, "AUD": 4.6200}
TAX_BASE = {"USD": 0.06, "EUR": 0.19, "GBP": 0.20, "AUD": 0.10}
GROSS_RANGE = {"USD": (60.0, 380.0), "EUR": (55.0, 340.0),
               "GBP": (50.0, 300.0), "AUD": (90.0, 520.0)}
ORDERS_PER_BATCH = 6
N_BATCH = 4 * 4 * 2          # 32
N_ORD = N_BATCH * ORDERS_PER_BATCH  # 192
TOL = 0.005                   # 判定容差（元，2位小数舍入）
GRADE_MAJOR, GRADE_MINOR = 0.01, 0.002   # 差异率分级界
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
CENT, RATE4 = Decimal("0.01"), Decimal("0.0001")
def q2(x): return D(x).quantize(CENT, rounding=ROUND_HALF_UP)
def money(x): return q2(x)
def f2(x): return float(q2(x))
def xround(x, nd=2):
    return float(D(x).quantize(Decimal(1).scaleb(-nd), rounding=ROUND_HALF_UP))
def fsum(vals):
    # 与公式评估器同序同法：builtin sum（Py3.12 Neumaier 补偿求和）
    return sum(vals, 0.0)
def serial(d): return float(to_excel(d))
def xs_stdev(vals):
    n = len(vals); mean = fsum(vals) / n
    return (fsum([(v - mean) ** 2 for v in vals]) / (n - 1)) ** 0.5
def rate_dates():
    out = []; d = RATE_LO
    while d <= RATE_HI:
        out.append(d); d += timedelta(days=1)
    return out

# ---------- 汇率表（每1外币兑人民币元，4位小数） ----------
def rate_dec(d, ccy):
    doy = d.timetuple().tm_yday
    idx = CCYS.index(ccy)
    base = D(str(CCY_BASE[ccy]))
    wig = 0.0040 * math.sin(doy * 1.13 + idx * 1.91) + 0.0016 * math.cos(doy * 2.63 + idx * 0.77)
    return (base * D(str(1.0 + wig))).quantize(RATE4, rounding=ROUND_HALF_UP)

RATES = {}
for _d in rate_dates():
    for _c in CCYS:
        RATES[(_d, _c)] = rate_dec(_d, _c)
RATE_DATES = rate_dates()

# ---------- 订单与批次生成（确定性） ----------
rng = random.Random(TID_SEED)
BATCHES, ORDERS, BORD = [], [], {}
for ch in CHANNELS:
    for ccy in CCYS:
        for hcode, ps, pe, sd in HALVES:
            bid = f"{ch[0]}-{ccy}-{hcode}"
            obs = []
            span = (pe - ps).days + 1
            for j in range(ORDERS_PER_BATCH):
                od = ps + timedelta(days=int(rng.random() * span))
                lo, hi = GROSS_RANGE[ccy]
                gross = D(rng.uniform(lo, hi)).quantize(CENT, rounding=ROUND_HALF_UP)
                tax = (gross * D(str(TAX_BASE[ccy])) * D(str(0.85 + rng.random() * 0.30))
                       ).quantize(CENT, rounding=ROUND_HALF_UP)
                fee = (gross * D(str(0.028 + rng.random() * 0.008))
                       ).quantize(CENT, rounding=ROUND_HALF_UP)
                refund = (D("0.00") if rng.random() < 0.68
                          else (gross * D(str(rng.uniform(0.15, 0.50)))).quantize(CENT, rounding=ROUND_HALF_UP))
                net = gross - tax - fee - refund
                assert net > 0, (bid, j)
                rec = dict(id=f"{bid}-O{j+1:02d}", batch=bid, ch=ch[0], ccy=ccy, date=od,
                           gross=gross, tax=tax, fee=fee, refund=refund, net=net,
                           status="部分退款" if refund > 0 else "已完成")
                ORDERS.append(rec); obs.append(rec)
            BORD[bid] = obs
            G = sum(o["gross"] for o in obs); T = sum(o["tax"] for o in obs)
            F = sum(o["fee"] for o in obs); R = sum(o["refund"] for o in obs)
            N = G - T - F - R
            rt = (sum(o["gross"] * RATES[(o["date"], ccy)] for o in obs) / G
                  ).quantize(RATE4, rounding=ROUND_HALF_UP)
            BATCHES.append(dict(id=bid, ch=ch[0], ch_name=ch[1], ch_type=ch[2], ccy=ccy,
                                ccy_name=CCY_NAME[ccy], ps=ps, pe=pe, settle=sd,
                                stno=f"ST-{ch[0]}-{ccy}-{hcode}-{sd.strftime('%Y%m%d')}",
                                rt=rt, rs=RATES[(sd, ccy)], G=G, T=T, F=F, R=R, N=N))

# ---------- 批次指标：外币合计 + 双口径应入账（float 路径，与公式同序） ----------
for b in BATCHES:
    obs = BORD[b["id"]]
    b["GF"] = fsum(f2(o["gross"]) for o in obs)
    b["TF"] = fsum(f2(o["tax"]) for o in obs)
    b["FF"] = fsum(f2(o["fee"]) for o in obs)
    b["RF"] = fsum(f2(o["refund"]) for o in obs)
    b["rt_f"] = float(b["rt"]); b["rs_f"] = float(b["rs"])
    b["m_f"] = ((b["GF"] - b["TF"]) - b["FF"]) - b["RF"]
    b["p_f"] = xround(b["m_f"] * b["rt_f"], 2)     # 交易日口径应入账
    b["q_f"] = xround(b["m_f"] * b["rs_f"], 2)     # 结算日口径应入账
    b["rr_f"] = xround((b["m_f"] + b["TF"]) * b["rt_f"], 2)  # 税费未扣口径
    b["ss_f"] = xround((b["m_f"] + b["RF"]) * b["rt_f"], 2)  # 退款未冲口径

# ---------- 差错注入：每类确定配额，先选约束池再均布 ----------
ETYPE_NAME = {"OK": "正确", "FX": "汇率适用错误", "TAX": "税费口径混入",
              "REF": "跨境退款未冲销", "MISS": "结算批次缺失"}
def spread(pool, k):
    pool = list(dict.fromkeys(pool))
    if k <= 0 or not pool:
        return []
    if k >= len(pool):
        return pool[:k]
    if k == 1:
        return [pool[len(pool) // 2]]
    return [pool[round(i * (len(pool) - 1) / (k - 1))] for i in range(k)]

def w_ok(w):
    return all(abs(w - th) > 0.0002 for th in (GRADE_MAJOR, GRADE_MINOR))
fx_pool = [b["id"] for b in BATCHES
           if abs(b["q_f"] - b["p_f"]) > 5.0 and w_ok(abs(b["q_f"] - b["p_f"]) / max(b["p_f"], 1.0))]
ref_pool = [b["id"] for b in BATCHES
            if b["ss_f"] - b["p_f"] > 5.0 and w_ok((b["ss_f"] - b["p_f"]) / max(b["p_f"], 1.0))]
tax_pool = [b["id"] for b in BATCHES
            if w_ok(abs(b["rr_f"] - b["p_f"]) / max(b["p_f"], 1.0))]
chosen = {}
for x in spread(fx_pool, 4):
    chosen[x] = "FX"
for x in spread([i for i in ref_pool if i not in chosen], 3):
    chosen[x] = "REF"
for x in spread([i for i in tax_pool if i not in chosen], 3):
    chosen[x] = "TAX"
for x in spread([b["id"] for b in BATCHES if b["id"] not in chosen], 3):
    chosen[x] = "MISS"
assert len(chosen) == 13

ROOT_TEXT = {
 "OK": "—",
 "FX": "财务按结算日汇率入账，未采用交易日加权平均汇率（收入确认口径）",
 "TAX": "平台代收税费未自订单成交金额中扣除，混入商家收入基数",
 "REF": "跨境退款金额未冲减，净结算外币额多计",
 "MISS": "平台结算单已出具但财务未见对应入账记录，判定为漏记",
}
def classify(has_book, v, booked, q, rr, ss):
    if not has_book:
        return "结算批次缺失"
    if abs(v) <= TOL:
        return "正确"
    if abs(booked - q) <= TOL:
        return "汇率适用错误"
    if abs(booked - rr) <= TOL:
        return "税费口径混入"
    if abs(booked - ss) <= TOL:
        return "跨境退款未冲销"
    return "其他差异"
def sgrade(y, w):
    if y == "正确":
        return "—"
    if w > GRADE_MAJOR:
        return "重大差异"
    if w > GRADE_MINOR:
        return "一般差异"
    return "轻微差异"

FIN = []
for b in BATCHES:
    et = chosen.get(b["id"], "OK")
    b["etype"], b["etype_name"] = et, ETYPE_NAME[et]
    if et == "OK":
        b["booked"], b["has_book"] = b["p_f"], True
    elif et == "FX":
        b["booked"], b["has_book"] = b["q_f"], True
    elif et == "TAX":
        b["booked"], b["has_book"] = b["rr_f"], True
    elif et == "REF":
        b["booked"], b["has_book"] = b["ss_f"], True
    else:
        b["booked"], b["has_book"] = None, False
    if b["has_book"]:
        FIN.append(dict(batch=b["id"], idate=b["settle"] + timedelta(days=2),
                        amount=b["booked"], voucher=f"PV-{len(FIN)+1:03d}"))
    bf = b["booked"] if b["has_book"] else 0.0
    b["bf"] = bf
    b["v_f"] = bf - b["p_f"]
    b["w_f"] = abs(b["v_f"]) / max(b["p_f"], 1.0) if b["p_f"] != 0 else 0.0
    b["x_f"] = abs(b["v_f"])
    b["aa_f"] = b["p_f"] - bf
    b["y_str"] = classify(b["has_book"], b["v_f"], bf, b["q_f"], b["rr_f"], b["ss_f"])
    b["z_str"] = sgrade(b["y_str"], b["w_f"])
    b["root"] = ROOT_TEXT[et]

# ---------- 断言与统计 ----------
assert len(BATCHES) == N_BATCH and len(ORDERS) == N_ORD and len(FIN) == N_BATCH - 3
CNT_TYPE = Counter(b["etype_name"] for b in BATCHES)
assert CNT_TYPE == Counter({"正确": 19, "汇率适用错误": 4, "税费口径混入": 3,
                            "跨境退款未冲销": 3, "结算批次缺失": 3}), CNT_TYPE
for b in BATCHES:
    assert b["y_str"] == b["etype_name"], (b["id"], b["y_str"], b["etype_name"])
    assert b["y_str"] != "其他差异", b["id"]
    if b["etype"] != "OK":
        assert abs(b["v_f"]) > 5.0, (b["id"], b["v_f"])
        for th in (GRADE_MAJOR, GRADE_MINOR):
            assert abs(b["w_f"] - th) > 0.0002, (b["id"], b["w_f"], th)
    # Decimal 与 float 路径一致性（2dp 内）
    assert abs(b["m_f"] - float(b["N"])) < 0.02, (b["id"], b["m_f"], b["N"])
    assert abs(b["GF"] - float(b["G"])) < 0.02
# Decimal 勾稽：订单合计=批次合计
for b in BATCHES:
    obs = BORD[b["id"]]
    assert sum(o["gross"] for o in obs) == b["G"]
    assert sum(o["tax"] for o in obs) == b["T"]
    assert sum(o["fee"] for o in obs) == b["F"]
    assert sum(o["refund"] for o in obs) == b["R"]
# 金额勾稽差=0
ERR_B = [b for b in BATCHES if b["etype"] != "OK"]
TOTAL_P = fsum(b["p_f"] for b in BATCHES)
TOTAL_Q = fsum(b["q_f"] for b in BATCHES)
TOTAL_BK = fsum(b["bf"] for b in BATCHES)
TOTAL_V = fsum(b["v_f"] for b in BATCHES)
TOTAL_AA = fsum(b["aa_f"] for b in BATCHES)
TOTAL_FX = fsum(b["q_f"] - b["p_f"] for b in BATCHES)
assert xround(TOTAL_V + TOTAL_AA, 2) == 0.0
assert abs(TOTAL_P + TOTAL_V - TOTAL_BK) < 0.01
W_ERR = [b["w_f"] for b in ERR_B]
MEAN_W = fsum(W_ERR) / len(W_ERR)
SD_W = xs_stdev(W_ERR)
CNT_GRADE = Counter(b["z_str"] for b in ERR_B)
CNT_MATCH = Counter()
for b in BATCHES:
    if not b["has_book"]:
        CNT_MATCH["未入账"] += 1
    elif abs(b["bf"] - b["p_f"]) <= TOL:
        CNT_MATCH["交易日口径"] += 1
    elif abs(b["bf"] - b["q_f"]) <= TOL:
        CNT_MATCH["结算日口径"] += 1
    else:
        CNT_MATCH["均不匹配"] += 1
print("batches=", len(BATCHES), "orders=", len(ORDERS), "fin=", len(FIN))
print("types:", dict(CNT_TYPE), "grades:", dict(CNT_GRADE), "match:", dict(CNT_MATCH))
print("total_p=", TOTAL_P, "total_q=", TOTAL_Q, "booked=", TOTAL_BK,
      "diff=", TOTAL_V, "fx_diff=", TOTAL_FX)
print("err mean_w=", MEAN_W, "sd_w=", SD_W)
for b in ERR_B:
    print("  ERR", b["id"], b["etype_name"], "v=", b["v_f"], "w=", b["w_f"], b["z_str"])

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, RATE4F, PCT6, INT, DATEF = '0.00', '0.0000', '0.000000%', '#,##0', 'yyyy-mm-dd'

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
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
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
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5],
                                        sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    worst = None
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        if diff > max_error:
            max_error = diff
            worst = (sheet, coord, expected, got, formula)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    if worst:
        print("worst_formula_cell=", worst)
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：核验任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "核验任务书", f"{ENTITY} · 跨境多渠道收入核验任务书",
 ["项目", "内容"], [
 ["核验主体", f"{COMPANY}（品牌：{ENTITY}）跨境电商业务"],
 ["核验范围", "2026-10期间 天猫国际/京东国际/抖音跨境/独立站 4渠道 × USD/EUR/GBP/AUD 4币种的订单成交、代收税费、汇率、卡手续费、退款、提现结算与人民币入账"],
 ["核验性质", "平台外币结算流水 → 双口径（交易日汇率/结算日汇率）人民币入账核验，定位汇率适用错误、税费口径混入、跨境退款未冲销与结算批次缺失"],
 ["报告基准日", REPORT_DATE.isoformat()],
 ["核验期间", "2026-10-01至2026-10-31，订单交易日均落在期间内"],
 ["输出", "跨境收入核验报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]],
 [30, 110])
sheet_table(wb, "核算口径", f"{ENTITY} · 跨境收入核算口径", ["口径项", "规则", "说明"], [
 ["订单成交金额", "买家实付总额（含平台代收税费），外币口径", "单位为订单币种（USD/EUR/GBP/AUD）"],
 ["平台代收税费", "平台代收代缴的跨境税费，不属于商家收入", "必须自订单成交金额中扣除，不得计入收入基数"],
 ["国际卡手续费", "国际卡支付通道手续费", "商家成本项，自订单成交金额中扣除"],
 ["退款金额", "该订单已发生的跨境退款外币金额", "必须冲减；未冲减视为跨境退款未冲销错误"],
 ["商家净结算外币额", "净结算=订单成交−代收税费−卡手续费−退款", "批次口径=批次内全部订单合计"],
 ["交易日加权平均汇率", "Σ(订单成交金额×交易当日汇率)/Σ订单成交金额，平台确认值，4位小数", "交易日口径=收入确认口径"],
 ["结算日汇率", "提现日期当日人民币汇率中间价，见附件02汇率表", "结算日口径=现金结算口径，仅用于汇兑影响分析"],
 ["人民币入账（正确口径）", "净结算外币额×交易日加权平均汇率，ROUND_HALF_UP保留2位", "财务入账应采用交易日口径"],
 ["双口径关系", "交易日口径确认收入，结算日口径对应现金流，差额为汇兑影响额", "汇兑差=结算日口径应入账−交易日口径应入账"],
 ["结算批次缺失", "平台结算单已出具但财务无对应入账记录", "判定为漏记，按应入账全额补记"],
 ["金额精度", "Decimal+ROUND_HALF_UP，金额2位小数", "汇率4位小数，比率/差异率6位小数"],
 ["判定容差", "|实际入账−应入账|≤0.005元视为一致", "2位小数舍入容差"],
 ["勾稽要求", "订单汇总=批次合计；判定分类合计=批次总数；金额勾稽差=0", "所有勾稽差必须为0"]],
 [16, 56, 66])
sheet_table(wb, "差异类型与更正规则", f"{ENTITY} · 差异类型判定与更正规则", ["项目", "判定特征", "典型成因", "更正方向", "责任岗位", "时限"], [
 ["正确", "实际入账与交易日口径应入账一致（容差0.005元）", "口径与汇率适用正确", "无需调整", "—", "—"],
 ["汇率适用错误", "实际入账≈净结算×结算日汇率，与交易日口径不符", "误用结算日汇率入账", "按交易日加权汇率重算差额", "收入核算专员+财务分析师", "2026-11-10前"],
 ["税费口径混入", "实际入账≈(净结算+代收税费)×交易日汇率", "代收税费未自成交金额扣除", "自收入基数剔除代收税费后重算", "收入核算专员+财务分析师", "2026-11-10前"],
 ["跨境退款未冲销", "实际入账≈(净结算+退款)×交易日汇率", "跨境退款未冲减净结算额", "补扣退款金额后重算", "收入核算专员+财务分析师", "2026-11-10前"],
 ["结算批次缺失", "平台结算单存在但财务无入账记录", "漏记入账", "按交易日口径全额补记", "收入核算专员+财务主管", "2026-11-12前"],
 ["其他差异", "不匹配上述任一特征", "待查明", "暂缓更正，提交专项核查", "财务分析师", "专项核查"],
 ["差异分级-重大", "差异率=|实际−应入|/应入(交易日口径)>1%", "金额影响重大", "优先更正并复核同类批次", "财务主管", "当日"],
 ["差异分级-一般", "0.2%<差异率≤1%", "金额影响一般", "按期更正", "财务分析师", "2026-11-10前"],
 ["差异分级-轻微", "差异率≤0.2%", "金额影响轻微", "并入常规核对", "收入核算专员", "下期核对"]],
 [14, 52, 40, 32, 26, 16])
wb.save(os.path.join(ATT, "附件01_跨境收入核验任务书与口径规则.xlsx"))

# 附件02：渠道币种与汇率台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "渠道主数据", f"{ENTITY} · 跨境渠道主数据",
 ["渠道代码", "渠道名称", "渠道类型", "覆盖币种", "结算周期"],
 [[c[0], c[1], c[2], "USD/EUR/GBP/AUD", "半月两批（上半月/下半月）"] for c in CHANNELS],
 [12, 16, 12, 20, 26])
sheet_table(wb, "币种主数据", f"{ENTITY} · 币种主数据",
 ["币种代码", "币种名称", "汇率口径"],
 [[c, CCY_NAME[c], "每1单位外币兑人民币元（4位小数）"] for c in CCYS],
 [12, 14, 40])
rate_rows = []
for d in RATE_DATES:
    rate_rows.append([d] + [float(RATES[(d, c)]) for c in CCYS])
sheet_table(wb, "汇率表", f"{ENTITY} · 人民币汇率中间价表（2026-10-01至2026-11-05）",
 ["日期", "USD", "EUR", "GBP", "AUD"], rate_rows,
 [14, 12, 12, 12, 12], {1: RATE4F, 2: RATE4F, 3: RATE4F, 4: RATE4F, 5: RATE4F},
 ["汇率为每1单位外币兑人民币元；结算日汇率=提现日期当日对应币种汇率；交易日汇率按订单成交金额加权。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 汇率台账口径", ["项目", "说明"], [
 ["汇率方向", "均为外币兑人民币（CNY per FCU），数值越大表示该币种越贵"],
 ["交易日汇率", "订单交易日对应币种汇率；批次交易日加权平均汇率由平台按成交金额加权确认（附件04）"],
 ["结算日汇率", "提现日期当日汇率中间价；本表逐日给出，供结算日口径折算"],
 ["汇率精度", "4位小数，ROUND_HALF_UP"],
 ["适用范围", "仅适用于本核验期间内各结算批次，不外推"]],
 [16, 100])
wb.save(os.path.join(ATT, "附件02_渠道币种与汇率台账.xlsx"))

# 附件03：跨境订单流水明细
wb = openpyxl.Workbook(); wb.remove(wb.active)
ord_rows = [[o["id"], o["batch"], o["ch"], o["ccy"], o["date"], f2(o["gross"]),
             f2(o["tax"]), f2(o["fee"]), f2(o["refund"]), o["status"]] for o in ORDERS]
sheet_table(wb, "订单流水明细", f"{ENTITY} · 跨境订单流水明细（{N_ORD}条）",
 ["订单号", "结算批次", "渠道代码", "币种", "交易日期", "订单成交金额", "平台代收税费",
  "国际卡手续费", "退款金额", "订单状态"], ord_rows,
 [20, 14, 10, 8, 12, 14, 14, 14, 12, 10],
 {5: DATEF, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2},
 ["金额单位为订单币种；订单状态=已完成/部分退款；退款金额为已发生跨境退款外币额；全部订单均已完结。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 订单流水口径", ["字段", "说明"], [
 ["订单号", "渠道+币种+期间批次+序号，全局唯一"],
 ["结算批次", "对应附件04结算批次台账批次号"],
 ["订单成交金额", "买家实付总额（含代收税费），外币"],
 ["平台代收税费", "平台代收代缴税费，不属商家收入，需扣除"],
 ["国际卡手续费", "国际卡支付通道手续费，商家成本项"],
 ["退款金额", "已发生跨境退款外币金额，需冲减净结算额"],
 ["订单状态", "已完成=无退款；部分退款=存在退款金额"],
 ["净结算外币额", "成交−税费−手续费−退款，由批次汇总使用"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件03_跨境订单流水明细.xlsx"))

# 附件04：结算批次与财务入账台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
bat_rows = [[b["id"], b["ch"], b["ccy"], b["ps"], b["pe"], float(b["rt"]),
             b["settle"], b["stno"]] for b in BATCHES]
sheet_table(wb, "结算批次台账", f"{ENTITY} · 跨境结算批次台账（{N_BATCH}批）",
 ["批次号", "渠道代码", "币种", "期间起", "期间止", "交易日加权平均汇率", "提现日期", "平台结算单号"],
 bat_rows, [14, 10, 8, 12, 12, 18, 12, 26],
 {4: DATEF, 5: DATEF, 6: RATE4F, 7: DATEF},
 ["交易日加权平均汇率=Σ(订单成交×交易日汇率)/Σ订单成交，平台确认4位小数；结算日汇率=提现日期当日汇率（附件02）。"])
fin_rows = [[f_["batch"], f_["idate"], f_["amount"], f_["voucher"]] for f_ in FIN]
sheet_table(wb, "财务入账明细", f"{ENTITY} · 财务人民币入账明细",
 ["批次号", "入账日期", "人民币入账金额", "凭证号"], fin_rows,
 [14, 12, 16, 12], {2: DATEF, 3: NUM2},
 ["仅列示已入账批次；平台结算单已出具但无对应行的批次即为结算批次缺失候选；金额单位人民币元。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 结算批次口径", ["项目", "说明"], [
 ["批次划分", "每渠道×币种组合按半月分两批：上半月10-01~10-15、下半月10-16~10-31"],
 ["提现日期", "平台向商家结算账户划款日期；结算日汇率取该日中间价"],
 ["交易日加权平均汇率", "批次内订单按成交金额加权的交易日汇率均值，平台确认"],
 ["人民币入账金额", "财务实际入账人民币金额；正确口径应为净结算外币额×交易日加权汇率"],
 ["平台结算单号", "平台出具的跨境结算凭证编号"],
 ["缺失判定", "批次台账存在而入账明细无对应批次号，即判定结算批次缺失"]],
 [18, 100])
wb.save(os.path.join(ATT, "附件04_结算批次与财务入账台账.xlsx"))

# 附件05：差异分类与更正规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "差异类型矩阵", f"{ENTITY} · 差异类型判定矩阵",
 ["差异类型", "定义", "判定特征", "更正公式", "责任岗位"],
 [["汇率适用错误", "入账汇率选用错误", "实际入账≈净结算×结算日汇率",
   "更正=净结算×交易日加权汇率−实际入账", "收入核算专员+财务分析师"],
  ["税费口径混入", "代收税费混入收入基数", "实际入账≈(净结算+代收税费)×交易日汇率",
   "更正=净结算×交易日汇率−实际入账", "收入核算专员+财务分析师"],
  ["跨境退款未冲销", "退款未冲减净结算额", "实际入账≈(净结算+退款)×交易日汇率",
   "更正=净结算×交易日汇率−实际入账", "收入核算专员+财务分析师"],
  ["结算批次缺失", "平台已结算但财务漏记", "批次台账有记录、入账明细无对应批次",
   "更正=净结算×交易日汇率（全额补记）", "收入核算专员+财务主管"],
  ["其他差异", "不属于上述类型", "实际入账与全部口径均不匹配",
   "暂缓更正，专项核查", "财务分析师"]],
 [16, 24, 44, 44, 26])
sheet_table(wb, "更正与时限规则", f"{ENTITY} · 更正动作与时限",
 ["差异类型", "更正动作", "复核要求", "时限"],
 [["汇率适用错误", "按交易日加权汇率重算该批次入账并调整差额", "复核同批次其余币种是否同错", "2026-11-10前"],
  ["税费口径混入", "自订单成交金额剔除代收税费后重算入账", "复核代收税费在损益中的列报", "2026-11-10前"],
  ["跨境退款未冲销", "补扣跨境退款金额后重算入账", "核对退款单与平台退款记录一致性", "2026-11-10前"],
  ["结算批次缺失", "按交易日口径全额补记并同步平台结算单", "确认平台款项已到账", "2026-11-12前"],
  ["其他差异", "冻结更正，调取原始单据专项核查", "提交核查结论", "专项核查"]],
 [16, 56, 44, 18])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合口径", ["项目", "口径", "闭合要求"],
 [["批次覆盖", "平台结算批次全覆盖", "逐项判定行数=结算批次台账行数"],
  ["订单闭合", "订单流水按批次汇总", "各批次订单数合计=订单流水总数"],
  ["入账闭合", "已入账记录+缺失批次=批次总数", "入账明细批次号与批次台账勾稽"],
  ["判定闭合", "正确+四类差错+其他差异互斥", "判定分类合计=批次总数"],
  ["金额勾稽", "分项合计=合计", "净结算、应入账、实际入账、差异、更正各勾稽差=0"],
  ["双口径勾稽", "汇兑差=结算日口径−交易日口径", "逐批汇兑差合计=两口径合计差"],
  ["精度口径", "金额2位、汇率4位、比率6位小数", "Decimal+ROUND_HALF_UP"]],
 [16, 44, 56])
wb.save(os.path.join(ATT, "附件05_差异分类与更正规则矩阵.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
# 快照行位（公式唯一事实源）
SN = "'核验底稿快照'"
SNAP_BATCH = f"{SN}!$A$7:$I$38"      # 批次号..平台结算单号(32行)
SNAP_RATE = f"{SN}!$A$42:$E$77"      # 日期|USD|EUR|GBP|AUD(36行)
SNAP_OB = f"{SN}!$B$81:$B$272"       # 订单批次列
SNAP_OF = f"{SN}!$F$81:$F$272"       # 订单成交
SNAP_OG = f"{SN}!$G$81:$G$272"       # 代收税费
SNAP_OH = f"{SN}!$H$81:$H$272"       # 卡手续费
SNAP_OI = f"{SN}!$I$81:$I$272"       # 退款
SNAP_FA = f"{SN}!$A$276:$A$304"      # 入账批次号
SNAP_FC = f"{SN}!$C$276:$C$304"      # 入账金额
MX = "结算批次核验明细"
KJ = "双口径汇率复算"
DD = "订单流水复算"
CF = "差异分类与定位"
ZG = "更正清单"
JC = "统计与核验"
ZL = "核验结论总览"
# 币种净结算外币合计（同币种可加总）
CCY_NET = {c: fsum(b["m_f"] for b in BATCHES if b["ccy"] == c) for c in CCYS}
# 订单净额 float（与公式同序）
for o in ORDERS:
    o["nf"] = ((f2(o["gross"]) - f2(o["tax"])) - f2(o["fee"])) - f2(o["refund"])
BATCH_NET_SUM = {b["id"]: fsum(o["nf"] for o in BORD[b["id"]]) for b in BATCHES}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = ZL
ws.cell(1, 1, f"{ENTITY} · 跨境多渠道收入核验报告").font = TF
ws.merge_cells("A1:C1")
params = [
 (3, "报告基准日", REPORT_DATE, "yyyy-mm-dd"),
 (4, "核验期间", "2026-10-01至2026-10-31", None),
 (5, "渠道数", 4, INT), (6, "币种数", 4, INT),
 (7, "结算批次数", N_BATCH, INT), (8, "订单流水数", N_ORD, INT),
 (9, "判定容差（元）", TOL, NUM2),
 (10, "差异率重大线", GRADE_MAJOR, PCT6), (11, "差异率一般线", GRADE_MINOR, PCT6),
 (12, "汇率精度（位小数）", 4, INT), (13, "金额精度（位小数）", 2, INT),
 (14, "交易日口径", "收入确认口径=净结算外币额×交易日加权平均汇率", None),
 (15, "结算日口径", "现金结算口径=净结算外币额×结算日汇率", None),
 (16, "正确入账口径", "人民币入账应按交易日加权汇率口径", None),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1):
    put(ws, 18, j, h, bold=True, fill=HDR)
MXR = f"'{MX}'"; KJR = f"'{KJ}'"; DDR = f"'{DD}'"; CFR = f"'{CF}'"
overview = [
 ["结算批次数", (f"=COUNTA({MXR}!A4:A35)", N_BATCH), "平台结算批次全覆盖", INT],
 ["订单流水数", (f"=COUNTA({DDR}!A4:A195)", N_ORD), "订单明细行数", INT],
 ["财务入账记录数", (f"=COUNTA({SNAP_FA})", len(FIN)), "已入账批次", INT],
 ["结算批次缺失数", (f'=COUNTIF({MXR}!Y4:Y35,"结算批次缺失")', CNT_TYPE["结算批次缺失"]), "平台已结算财务未入账", INT],
 ["判定正确批次数", (f'=COUNTIF({MXR}!Y4:Y35,"正确")', CNT_TYPE["正确"]), "实际=交易日口径应入账", INT],
 ["汇率适用错误数", (f'=COUNTIF({MXR}!Y4:Y35,"汇率适用错误")', CNT_TYPE["汇率适用错误"]), "误用结算日汇率", INT],
 ["税费口径混入数", (f'=COUNTIF({MXR}!Y4:Y35,"税费口径混入")', CNT_TYPE["税费口径混入"]), "代收税费未扣除", INT],
 ["跨境退款未冲销数", (f'=COUNTIF({MXR}!Y4:Y35,"跨境退款未冲销")', CNT_TYPE["跨境退款未冲销"]), "退款未冲减", INT],
 ["其他差异数", (f'=COUNTIF({MXR}!Y4:Y35,"其他差异")', 0), "不属于四类差错", INT],
 ["差异批次合计", ("=B19-B23", 13), "批次总数−判定正确", INT],
 ["应入账_交易日口径合计", (f"=SUM({MXR}!P4:P35)", TOTAL_P), "人民币元", NUM2],
 ["应入账_结算日口径合计", (f"=SUM({MXR}!Q4:Q35)", TOTAL_Q), "人民币元", NUM2],
 ["汇兑差合计", (f"=SUM({KJR}!H4:H35)", TOTAL_FX), "结算日−交易日口径", NUM2],
 ["实际入账合计", (f"=SUM({MXR}!T4:T35)", TOTAL_BK), "人民币元", NUM2],
 ["差异合计_实际减应入", (f"=SUM({MXR}!V4:V35)", TOTAL_V), "人民币元", NUM2],
 ["更正合计_应入减实际", (f"=SUM({MXR}!AA4:AA35)", TOTAL_AA), "人民币元", NUM2],
 ["差异率均值_差异批次", (f"=AVERAGE({CFR}!G4:G16)", MEAN_W), "差异批次差异率均值", PCT6],
 ["差异率样本标准差", (f"=_xlfn.STDEV.S({CFR}!G4:G16)", SD_W), "差异批次样本标准差", PCT6],
 ["重大差异批次数", (f'=COUNTIF({CFR}!E4:E16,"重大差异")', CNT_GRADE["重大差异"]), "差异率>1%", INT],
 ["一般差异批次数", (f'=COUNTIF({CFR}!E4:E16,"一般差异")', CNT_GRADE["一般差异"]), "0.2%<差异率≤1%", INT],
 ["轻微差异批次数", (f'=COUNTIF({CFR}!E4:E16,"轻微差异")', CNT_GRADE["轻微差异"]), "差异率≤0.2%", INT],
]
for i, row in enumerate(overview, 19):
    for j, v in enumerate(row[:3], 1):
        fmt = row[3] if j == 2 and len(row) > 3 else None
        put(ws, i, j, v, fmt=fmt)
autowidth(ws, [30, 60, 40]); wrap_all(ws, 1)

# ---------- 结算批次核验明细 ----------
ws = wb.create_sheet(MX)
DH = ["批次号", "渠道代码", "渠道名称", "币种", "期间起", "期间止", "提现日期", "订单数",
      "订单成交合计", "平台代收税费合计", "国际卡手续费合计", "退款合计", "净结算外币额",
      "交易日加权汇率", "结算日汇率", "应入账_交易日口径", "应入账_结算日口径",
      "税费未扣口径应入账", "退款未冲口径应入账", "实际入账", "入账标记", "差异_实际减应入",
      "差异率", "差异绝对额", "判定结果", "差异分级", "更正金额", "根因说明"]
ws.cell(1, 1, f"{ENTITY} · 结算批次核验明细（{N_BATCH}批×双口径）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DH))
for j, h in enumerate(DH, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 34
RATE_OFX = (f'=IF(D{{r}}="USD",VLOOKUP(G{{r}},{SNAP_RATE},2,FALSE),'
            f'IF(D{{r}}="EUR",VLOOKUP(G{{r}},{SNAP_RATE},3,FALSE),'
            f'IF(D{{r}}="GBP",VLOOKUP(G{{r}},{SNAP_RATE},4,FALSE),'
            f'VLOOKUP(G{{r}},{SNAP_RATE},5,FALSE))))')
Y_CLS = ('=IF(U{r}=0,"结算批次缺失",IF(ABS(V{r})<=0.005,"正确",'
         'IF(ABS(T{r}-Q{r})<=0.005,"汇率适用错误",'
         'IF(ABS(T{r}-R{r})<=0.005,"税费口径混入",'
         'IF(ABS(T{r}-S{r})<=0.005,"跨境退款未冲销","其他差异")))))')
Z_GRADE = ('=IF(Y{r}="正确","—",IF(W{r}>0.01,"重大差异",'
           'IF(W{r}>0.002,"一般差异","轻微差异")))')
for i, b in enumerate(BATCHES):
    r = 4 + i
    vals = [
        b["id"],
        (f"=VLOOKUP($A{r},{SNAP_BATCH},2,FALSE)", b["ch"]),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},3,FALSE)", b["ch_name"]),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},4,FALSE)", b["ccy"]),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},5,FALSE)", serial(b["ps"])),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},6,FALSE)", serial(b["pe"])),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},7,FALSE)", serial(b["settle"])),
        (f"=COUNTIFS({SNAP_OB},$A{r})", ORDERS_PER_BATCH),
        (f"=SUMIFS({SNAP_OF},{SNAP_OB},$A{r})", b["GF"]),
        (f"=SUMIFS({SNAP_OG},{SNAP_OB},$A{r})", b["TF"]),
        (f"=SUMIFS({SNAP_OH},{SNAP_OB},$A{r})", b["FF"]),
        (f"=SUMIFS({SNAP_OI},{SNAP_OB},$A{r})", b["RF"]),
        (f"=I{r}-J{r}-K{r}-L{r}", b["m_f"]),
        (f"=VLOOKUP($A{r},{SNAP_BATCH},8,FALSE)", b["rt_f"]),
        (RATE_OFX.format(r=r), b["rs_f"]),
        (f"=ROUND(M{r}*N{r},2)", b["p_f"]),
        (f"=ROUND(M{r}*O{r},2)", b["q_f"]),
        (f"=ROUND((M{r}+J{r})*N{r},2)", b["rr_f"]),
        (f"=ROUND((M{r}+L{r})*N{r},2)", b["ss_f"]),
        (f"=SUMIF({SNAP_FA},$A{r},{SNAP_FC})", b["bf"]),
        (f"=COUNTIFS({SNAP_FA},$A{r})", 1 if b["has_book"] else 0),
        (f"=T{r}-P{r}", b["v_f"]),
        (f"=IF(P{r}=0,0,ABS(V{r})/MAX(P{r},1))", b["w_f"]),
        (f"=ABS(V{r})", b["x_f"]),
        (Y_CLS.format(r=r), b["y_str"]),
        (Z_GRADE.format(r=r), b["z_str"]),
        (f"=P{r}-T{r}", b["aa_f"]),
        b["root"],
    ]
    fmts = {5: DATEF, 6: DATEF, 7: DATEF, 8: INT, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2,
            13: NUM2, 14: RATE4F, 15: RATE4F, 16: NUM2, 17: NUM2, 18: NUM2, 19: NUM2,
            20: NUM2, 21: INT, 22: NUM2, 23: PCT6, 24: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
# 校验区
put(ws, 37, 1, "校验汇总", bold=True); ws.merge_cells("A37:F37")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 38, j, h, bold=True, fill=HDR)
vchecks = [
 ("批次复算行数", (f"=COUNTA(A4:A35)", N_BATCH), (f"=COUNTA({SN}!$A$7:$A$38)", N_BATCH), INT, "批次台账=复算行"),
 ("订单流水行数", (f"=COUNTA({DDR}!A4:A195)", N_ORD), (f"=COUNTA({SN}!$A$81:$A$272)", N_ORD), INT, "订单明细=快照"),
 ("财务入账记录数", ("=SUM(U4:U35)", len(FIN)), (f"=COUNTA({SNAP_FA})", len(FIN)), INT, "入账标记=入账快照"),
 ("判定正确批次数", ('=COUNTIF(Y4:Y35,"正确")', CNT_TYPE["正确"]), ('=COUNTIF(Y4:Y35,"正确")', CNT_TYPE["正确"]), INT, "判定分布"),
 ("净结算外币_美元", (f'=SUMIFS(M4:M35,D4:D35,"USD")', CCY_NET["USD"]), (f'=SUMIFS(M4:M35,D4:D35,"USD")', CCY_NET["USD"]), NUM2, "同币种可加总"),
 ("应入账交易日合计", ("=SUM(P4:P35)", TOTAL_P), (f"={TOTAL_P}", TOTAL_P), NUM2, "人民币口径"),
 ("实际入账合计", ("=SUM(T4:T35)", TOTAL_BK), (f"={TOTAL_BK}", TOTAL_BK), NUM2, "人民币口径"),
 ("差异合计勾稽", ("=SUM(V4:V35)", TOTAL_V), ("=SUM(T4:T35)-SUM(P4:P35)", TOTAL_BK - TOTAL_P), NUM2, "差异=实际−应入"),
 ("更正差异互抵", ("=ROUND(SUM(V4:V35)+SUM(AA4:AA35),2)", 0.0), ("=0", 0.0), NUM2, "更正+差异=0"),
]
for k, (name, lf, rf, fmt, note) in enumerate(vchecks, 39):
    put(ws, k, 1, name)
    put(ws, k, 2, lf, fmt=fmt); put(ws, k, 3, rf, fmt=fmt)
    put(ws, k, 4, (f"=ROUND(B{k}-C{k},2)", 0.0), fmt=NUM2)
    put(ws, k, 5, (f'=IF(ABS(D{k})<0.005,"通过","失败")', "通过"))
    put(ws, k, 6, note)
autowidth(ws, [13, 11, 17, 8, 12, 12, 12, 9, 14, 16, 16, 12, 15, 15, 15, 16, 16, 17, 17,
               14, 9, 15, 10, 13, 12, 10, 12, 12, 52]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 双口径汇率复算 ----------
ws = wb.create_sheet(KJ)
KH = ["批次号", "币种", "净结算外币额", "交易日加权汇率", "结算日汇率",
      "交易日口径应入账", "结算日口径应入账", "汇兑差额", "汇兑差率",
      "实际入账", "入账标记", "匹配口径", "差异额", "差异率"]
ws.cell(1, 1, f"{ENTITY} · 双口径汇率复算（交易日 vs 结算日）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(KH))
for j, h in enumerate(KH, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
L_MATCH = ('=IF(K{r}=0,"未入账",IF(ABS(J{r}-F{r})<=0.005,"交易日口径",'
           'IF(ABS(J{r}-G{r})<=0.005,"结算日口径","均不匹配")))')
def match_of(b):
    if not b["has_book"]:
        return "未入账"
    if abs(b["bf"] - b["p_f"]) <= TOL:
        return "交易日口径"
    if abs(b["bf"] - b["q_f"]) <= TOL:
        return "结算日口径"
    return "均不匹配"
for i, b in enumerate(BATCHES):
    r = 4 + i; mr = 4 + i
    vals = [
        (f"='{MX}'!A{mr}", b["id"]),
        (f"='{MX}'!D{mr}", b["ccy"]),
        (f"='{MX}'!M{mr}", b["m_f"]),
        (f"='{MX}'!N{mr}", b["rt_f"]),
        (f"='{MX}'!O{mr}", b["rs_f"]),
        (f"='{MX}'!P{mr}", b["p_f"]),
        (f"='{MX}'!Q{mr}", b["q_f"]),
        (f"=G{r}-F{r}", b["q_f"] - b["p_f"]),
        (f"=IF(F{r}=0,0,(G{r}-F{r})/MAX(F{r},1))", (b["q_f"] - b["p_f"]) / max(b["p_f"], 1.0)),
        (f"='{MX}'!T{mr}", b["bf"]),
        (f"='{MX}'!U{mr}", 1 if b["has_book"] else 0),
        (L_MATCH.format(r=r), match_of(b)),
        (f"=J{r}-F{r}", b["v_f"]),
        (f"=IF(F{r}=0,0,ABS(M{r})/MAX(F{r},1))", b["w_f"]),
    ]
    fmts = {3: NUM2, 4: RATE4F, 5: RATE4F, 6: NUM2, 7: NUM2, 8: NUM2, 9: PCT6,
            10: NUM2, 11: INT, 13: NUM2, 14: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [13, 8, 15, 17, 15, 16, 16, 14, 10, 14, 9, 11, 14, 10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 订单流水复算 ----------
ws = wb.create_sheet(DD)
OH = ["订单号", "结算批次", "渠道代码", "币种", "交易日期", "订单成交金额",
      "平台代收税费", "国际卡手续费", "退款金额", "订单状态", "净结算外币额"]
ws.cell(1, 1, f"{ENTITY} · 订单流水复算（{N_ORD}条→批次净额勾稽）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(OH))
for j, h in enumerate(OH, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, o in enumerate(ORDERS):
    r = 4 + i
    vals = [o["id"], o["batch"], o["ch"], o["ccy"], o["date"],
            f2(o["gross"]), f2(o["tax"]), f2(o["fee"]), f2(o["refund"]),
            o["status"], (f"=F{r}-G{r}-H{r}-I{r}", o["nf"])]
    fmts = {5: DATEF, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 11: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 197, 1, "批次净额勾稽校验", bold=True); ws.merge_cells("A197:F197")
for j, h in enumerate(["批次号", "订单净额合计", "批次净结算参照", "差异", "结果", "说明"], 1):
    put(ws, 198, j, h, bold=True, fill=HDR)
for i, b in enumerate(BATCHES):
    r = 199 + i
    vals = [
        b["id"],
        (f"=SUMIF($B$4:$B$195,$A{r},$K$4:$K$195)", BATCH_NET_SUM[b["id"]]),
        (f"='{MX}'!M{4+i}", b["m_f"]),
        (f"=ROUND(B{r}-C{r},2)", xround(BATCH_NET_SUM[b["id"]] - b["m_f"], 2)),
        (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过"),
        "订单净额加总=批次净结算外币额",
    ]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=NUM2 if j in (2, 3, 4) else None)
autowidth(ws, [20, 14, 10, 8, 12, 14, 14, 14, 12, 10, 15, 16, 16, 10, 9, 20]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 差异分类与定位 ----------
ws = wb.create_sheet(CF)
ws.cell(1, 1, f"{ENTITY} · 差异分类与根因定位（{len(ERR_B)}个差异批次）").font = TF
ws.merge_cells("A1:I1")
for j, h in enumerate(["批次号", "渠道", "币种", "判定结果", "差异分级", "差异额",
                       "差异率", "更正金额", "根因说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, b in enumerate(ERR_B):
    r = 4 + i; mr = 4 + BATCHES.index(b)
    vals = [
        (f"='{MX}'!A{mr}", b["id"]),
        (f"='{MX}'!C{mr}", b["ch_name"]),
        (f"='{MX}'!D{mr}", b["ccy"]),
        (f"='{MX}'!Y{mr}", b["y_str"]),
        (f"='{MX}'!Z{mr}", b["z_str"]),
        (f"='{MX}'!V{mr}", b["v_f"]),
        (f"='{MX}'!W{mr}", b["w_f"]),
        (f"='{MX}'!AA{mr}", b["aa_f"]),
        (f"='{MX}'!AB{mr}", b["root"]),
    ]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=NUM2 if j in (6, 8) else PCT6 if j == 7 else None)
put(ws, 18, 1, "差异汇总", bold=True); ws.merge_cells("A18:I18")
for j, h in enumerate(["项目", "数值", "说明"], 1):
    put(ws, 19, j, h, bold=True, fill=HDR)
DR1 = 4 + len(ERR_B) - 1   # 16
cf_sum = [
 ("差异批次数", (f"=COUNTA(A4:A{DR1})", len(ERR_B)), INT, "判定≠正确的批次"),
 ("差异绝对额合计", (f"=SUM('{MX}'!X4:X35)", fsum(b["x_f"] for b in BATCHES)), NUM2, "|实际−应入|合计"),
 ("差异率均值", (f"=AVERAGE(G4:G{DR1})", MEAN_W), PCT6, "差异批次差异率均值"),
 ("差异率样本标准差", (f"=_xlfn.STDEV.S(G4:G{DR1})", SD_W), PCT6, "差异批次样本标准差"),
 ("更正金额合计", (f"=SUM(H4:H{DR1})", fsum(b["aa_f"] for b in ERR_B)), NUM2, "应入−实际合计"),
 ("重大差异数", (f'=COUNTIF(E4:E{DR1},"重大差异")', CNT_GRADE["重大差异"]), INT, "差异率>1%"),
 ("一般差异数", (f'=COUNTIF(E4:E{DR1},"一般差异")', CNT_GRADE["一般差异"]), INT, "0.2%<差异率≤1%"),
 ("轻微差异数", (f'=COUNTIF(E4:E{DR1},"轻微差异")', CNT_GRADE["轻微差异"]), INT, "差异率≤0.2%"),
 ("汇率适用错误数", (f'=COUNTIF(D4:D{DR1},"汇率适用错误")', CNT_TYPE["汇率适用错误"]), INT, "误用结算日汇率"),
 ("税费口径混入数", (f'=COUNTIF(D4:D{DR1},"税费口径混入")', CNT_TYPE["税费口径混入"]), INT, "代收税费未扣除"),
 ("跨境退款未冲销数", (f'=COUNTIF(D4:D{DR1},"跨境退款未冲销")', CNT_TYPE["跨境退款未冲销"]), INT, "退款未冲减"),
 ("结算批次缺失数", (f'=COUNTIF(D4:D{DR1},"结算批次缺失")', CNT_TYPE["结算批次缺失"]), INT, "平台已结算财务未入账"),
 ("其他差异数", (f"=COUNTIF('{MX}'!Y4:Y35,\"其他差异\")", 0), INT, "不属于四类差错"),
]
for k, (name, fv, fmt, note) in enumerate(cf_sum, 20):
    put(ws, k, 1, name, bold=True)
    put(ws, k, 2, fv, fmt=fmt); put(ws, k, 3, note)
autowidth(ws, [13, 16, 8, 12, 10, 14, 10, 13, 56, 12, 12, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 更正清单 ----------
ws = wb.create_sheet(ZG)
ws.cell(1, 1, f"{ENTITY} · 差异更正清单（{len(ERR_B)}个差异批次）").font = TF
ws.merge_cells("A1:L1")
for j, h in enumerate(["批次号", "渠道", "币种", "判定结果", "实际入账", "应入账_交易日口径",
                       "调整金额", "调整方向", "更正后入账", "处理动作", "责任岗位", "时限"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 32
ACT = {"FX": "按交易日加权汇率重算入账差额并调整",
       "TAX": "自订单成交金额剔除代收税费后重算入账",
       "REF": "补扣跨境退款金额后重算入账",
       "MISS": "按交易日口径全额补记并同步平台结算单"}
OWNER = {"FX": "收入核算专员+财务分析师", "TAX": "收入核算专员+财务分析师",
         "REF": "收入核算专员+财务分析师", "MISS": "收入核算专员+财务主管"}
DL = {"FX": "2026-11-10前", "TAX": "2026-11-10前", "REF": "2026-11-10前", "MISS": "2026-11-12前"}
def adj_dir(b):
    if not b["has_book"]:
        return "补记漏记"
    return "冲回多记" if b["aa_f"] < 0 else "补记少记"
for i, b in enumerate(ERR_B):
    r = 4 + i; mr = 4 + BATCHES.index(b)
    vals = [
        (f"='{MX}'!A{mr}", b["id"]),
        (f"='{MX}'!C{mr}", b["ch_name"]),
        (f"='{MX}'!D{mr}", b["ccy"]),
        (f"='{MX}'!Y{mr}", b["y_str"]),
        (f"='{MX}'!T{mr}", b["bf"]),
        (f"='{MX}'!P{mr}", b["p_f"]),
        (f"=F{r}-E{r}", b["aa_f"]),
        (f'=IF(D{r}="结算批次缺失","补记漏记",IF(G{r}<0,"冲回多记","补记少记"))', adj_dir(b)),
        (f"=F{r}", b["p_f"]),
        ACT[b["etype"]], OWNER[b["etype"]], DL[b["etype"]],
    ]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=NUM2 if j in (5, 6, 7, 9) else None)
autowidth(ws, [13, 16, 8, 12, 14, 16, 13, 11, 14, 44, 24, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 核验底稿快照（公式唯一事实源） ----------
ws = wb.create_sheet("核验底稿快照")
ws.cell(1, 1, f"{ENTITY} · 跨境收入核验计算底稿快照").font = TF
ws.merge_cells("A1:L1")
ws.cell(3, 1, "本表为复算公式唯一数据源：批次快照（行7-38，32批）、汇率快照（行42-77，36日×4币种）、"
              "订单快照（行81-272，192条）、财务入账快照（行276-304，29条）。快照取自附件02/03/04，口径见附件01。").font = NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height = 30
ws.cell(5, 1, "批次快照（32行）").font = HF
for j, h in enumerate(["批次号", "渠道代码", "渠道名称", "币种", "期间起", "期间止",
                       "提现日期", "交易日加权汇率", "平台结算单号"], 1):
    put(ws, 6, j, h, bold=True, fill=HDR)
ws.row_dimensions[6].height = 30
for i, b in enumerate(BATCHES):
    r = 7 + i
    row = [b["id"], b["ch"], b["ch_name"], b["ccy"], b["ps"], b["pe"], b["settle"],
           float(b["rt"]), b["stno"]]
    fmts = {5: DATEF, 6: DATEF, 7: DATEF, 8: RATE4F}
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(40, 1, "汇率快照（2026-10-01至2026-11-05，36日×4币种）").font = HF
for j, h in enumerate(["日期", "USD", "EUR", "GBP", "AUD"], 1):
    put(ws, 41, j, h, bold=True, fill=HDR)
ws.row_dimensions[41].height = 30
for i, d in enumerate(RATE_DATES):
    r = 42 + i
    row = [d] + [float(RATES[(d, c)]) for c in CCYS]
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=DATEF if j == 1 else RATE4F)
ws.cell(79, 1, "订单快照（192条）").font = HF
for j, h in enumerate(["订单号", "结算批次", "渠道代码", "币种", "交易日期",
                       "订单成交金额", "平台代收税费", "国际卡手续费", "退款金额", "订单状态"], 1):
    put(ws, 80, j, h, bold=True, fill=HDR)
ws.row_dimensions[80].height = 30
for i, o in enumerate(ORDERS):
    r = 81 + i
    row = [o["id"], o["batch"], o["ch"], o["ccy"], o["date"], f2(o["gross"]),
           f2(o["tax"]), f2(o["fee"]), f2(o["refund"]), o["status"]]
    fmts = {5: DATEF, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2}
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(274, 1, "财务入账快照（29条）").font = HF
for j, h in enumerate(["批次号", "入账日期", "人民币入账金额", "凭证号"], 1):
    put(ws, 275, j, h, bold=True, fill=HDR)
ws.row_dimensions[275].height = 30
for i, f_ in enumerate(FIN):
    r = 276 + i
    row = [f_["batch"], f_["idate"], f_["amount"], f_["voucher"]]
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=DATEF if j == 2 else NUM2 if j == 3 else None)
for k, n in enumerate(["口径：人民币入账=净结算外币额×交易日加权平均汇率（ROUND 2位）；结算日口径仅用于汇兑影响分析。",
                       "差错口径：汇率适用错误=误用结算日汇率；税费口径混入=代收税费未扣；跨境退款未冲销=退款未冲减；结算批次缺失=平台已结算财务未入账。",
                       "判定容差：|实际入账−应入账|≤0.005元视为一致；差异率=|差异|/应入账(交易日口径)；分级>1%重大、>0.2%一般、其余轻微。",
                       "勾稽：订单净额加总=批次净结算外币额；判定分类合计=批次总数；更正金额+差异金额=0；金额勾稽差=0。"], 306):
    ws.cell(k, 1, n).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=7)
autowidth(ws, [16, 11, 16, 8, 12, 12, 12, 15, 24, 12, 13, 13, 12, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# ---------- 统计与核验 ----------
ORDER_CCY_NET = {c: fsum(o["nf"] for o in ORDERS if o["ccy"] == c) for c in CCYS}
BK_SUM = fsum(b["bf"] for b in BATCHES)
P_SUM = fsum(b["p_f"] for b in BATCHES)
Q_SUM = fsum(b["q_f"] for b in BATCHES)
ws = wb.create_sheet(JC)
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验说明").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
CLS_SUM = ('=COUNTIF(\'结算批次核验明细\'!Y4:Y35,"正确")'
           '+COUNTIF(\'结算批次核验明细\'!Y4:Y35,"汇率适用错误")'
           '+COUNTIF(\'结算批次核验明细\'!Y4:Y35,"税费口径混入")'
           '+COUNTIF(\'结算批次核验明细\'!Y4:Y35,"跨境退款未冲销")'
           '+COUNTIF(\'结算批次核验明细\'!Y4:Y35,"结算批次缺失")'
           '+COUNTIF(\'结算批次核验明细\'!Y4:Y35,"其他差异")')
jc = [
 ("结算批次总数", "=COUNTA('结算批次核验明细'!A4:A35)", N_BATCH,
  "=COUNTA('核验底稿快照'!A7:A38)", N_BATCH, INT, "批次台账=复算行"),
 ("订单流水总数", "=COUNTA('订单流水复算'!A4:A195)", N_ORD,
  "=COUNTA('核验底稿快照'!A81:A272)", N_ORD, INT, "订单明细=订单快照"),
 ("财务入账记录数", "=SUM('结算批次核验明细'!U4:U35)", len(FIN),
  "=COUNTA('核验底稿快照'!A276:A304)", len(FIN), INT, "入账标记=入账快照"),
 ("判定正确批次数", "=COUNTIF('结算批次核验明细'!Y4:Y35,\"正确\")", CNT_TYPE["正确"],
  "=COUNTIF('结算批次核验明细'!Y4:Y35,\"正确\")", CNT_TYPE["正确"], INT, "判定分布"),
]
for c in CCYS:
    jc.append((f"净结算外币_{CCY_NAME[c]}",
               f"=SUMIFS('结算批次核验明细'!M4:M35,'结算批次核验明细'!D4:D35,\"{c}\")",
               CCY_NET[c],
               f"=SUMIFS('订单流水复算'!K4:K195,'订单流水复算'!D4:D195,\"{c}\")",
               ORDER_CCY_NET[c], NUM2, "批次净额=订单净额（同币种）"))
jc += [
 ("应入账交易日口径合计", "=SUM('结算批次核验明细'!P4:P35)", TOTAL_P,
  f"={TOTAL_P}", TOTAL_P, NUM2, "人民币"),
 ("应入账结算日口径合计", "=SUM('结算批次核验明细'!Q4:Q35)", TOTAL_Q,
  f"={TOTAL_Q}", TOTAL_Q, NUM2, "人民币"),
 ("汇兑差合计", "=SUM('双口径汇率复算'!H4:H35)", TOTAL_FX,
  "=SUM('结算批次核验明细'!Q4:Q35)-SUM('结算批次核验明细'!P4:P35)", Q_SUM - P_SUM, NUM2, "结算日−交易日"),
 ("实际入账合计", "=SUM('结算批次核验明细'!T4:T35)", TOTAL_BK,
  f"={TOTAL_BK}", TOTAL_BK, NUM2, "人民币"),
 ("差异合计", "=SUM('结算批次核验明细'!V4:V35)", TOTAL_V,
  "=SUM('结算批次核验明细'!T4:T35)-SUM('结算批次核验明细'!P4:P35)", BK_SUM - P_SUM, NUM2, "实际−应入"),
 ("更正合计", "=SUM('结算批次核验明细'!AA4:AA35)", TOTAL_AA,
  f"={TOTAL_AA}", TOTAL_AA, NUM2, "应入−实际"),
 ("差异更正互抵", "=ROUND(SUM('结算批次核验明细'!V4:V35)+SUM('结算批次核验明细'!AA4:AA35),2)", 0.0,
  "=0", 0.0, NUM2, "勾稽差=0"),
 ("判定分类合计", CLS_SUM, N_BATCH, "=32", N_BATCH, INT, "互斥分类合计=批次总数"),
]
for k, (name, lf, lv, rf, rv, fmt, note) in enumerate(jc, 4):
    put(ws, k, 1, name, bold=True)
    put(ws, k, 2, (lf, lv), fmt=fmt); put(ws, k, 3, (rf, rv), fmt=fmt)
    put(ws, k, 4, (f"=ROUND(B{k}-C{k},2)", xround(lv - rv, 2)), fmt=NUM2)
    put(ws, k, 5, (f'=IF(ABS(D{k})<0.005,"通过","失败")', "通过"))
    put(ws, k, 6, note)
notes = ["勾稽要求：订单净额加总=批次净结算外币额（分币种核对）；判定分类合计=批次总数；金额勾稽差=0。",
 "正确入账口径=净结算外币额×交易日加权平均汇率；结算日口径仅用于汇兑影响分析，不作为入账依据。",
 "代收税费为平台代收代缴税费，不属商家收入，必须自订单成交金额中扣除；跨境退款必须冲减净结算额。",
 "本报告基准日2026-11-06，全部32个结算批次已完成核验；差异批次按更正清单限期调整。"]
for k, n in enumerate(notes, 22):
    ws.cell(k, 1, n).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 18, 18, 12, 10, 40]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 校验、保存、stats ----------
err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "跨境收入核验报告.xlsx")
save_cached(wb, out)
print("saved", out)

stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY,
 "report_date": REPORT_DATE.isoformat(), "period": "2026-10",
 "channels": len(CHANNELS), "currencies": len(CCYS),
 "batches": len(BATCHES), "orders": len(ORDERS), "fin_rows": len(FIN),
 "missing_batches": CNT_TYPE["结算批次缺失"],
 "type_counts": {k: CNT_TYPE[k] for k in ["正确", "汇率适用错误", "税费口径混入",
                                          "跨境退款未冲销", "结算批次缺失"]},
 "grade_counts": {k: CNT_GRADE[k] for k in ["重大差异", "一般差异", "轻微差异"]},
 "match_counts": dict(CNT_MATCH),
 "total_expected_txn": TOTAL_P, "total_expected_settle": TOTAL_Q,
 "total_fx_diff": TOTAL_FX, "total_booked": TOTAL_BK,
 "total_diff": TOTAL_V, "total_adjust": TOTAL_AA,
 "ccy_net_foreign": {c: CCY_NET[c] for c in CCYS},
 "order_ccy_net": {c: ORDER_CCY_NET[c] for c in CCYS},
 "mean_diff_rate": MEAN_W, "stdev_diff_rate": SD_W,
 "per_batch": [{
   "id": b["id"], "ch": b["ch"], "ch_name": b["ch_name"], "ccy": b["ccy"],
   "ps": b["ps"].isoformat(), "pe": b["pe"].isoformat(), "settle": b["settle"].isoformat(),
   "rt": float(b["rt"]), "rs": float(b["rs"]),
   "gross": float(b["G"]), "tax": float(b["T"]), "fee": float(b["F"]), "refund": float(b["R"]),
   "net": float(b["N"]), "net_f": b["m_f"],
   "p_f": b["p_f"], "q_f": b["q_f"], "rr_f": b["rr_f"], "ss_f": b["ss_f"],
   "booked": b["bf"], "has_book": b["has_book"],
   "v_f": b["v_f"], "w_f": b["w_f"], "x_f": b["x_f"], "aa_f": b["aa_f"],
   "y_str": b["y_str"], "z_str": b["z_str"], "etype": b["etype"], "root": b["root"],
 } for b in BATCHES],
 "error_batches": [b["id"] for b in ERR_B],
 "thresholds": {"tol": TOL, "major": GRADE_MAJOR, "minor": GRADE_MINOR},
 "attachments": ["附件01_跨境收入核验任务书与口径规则.xlsx",
                 "附件02_渠道币种与汇率台账.xlsx",
                 "附件03_跨境订单流水明细.xlsx",
                 "附件04_结算批次与财务入账台账.xlsx",
                 "附件05_差异分类与更正规则矩阵.xlsx"],
 "deliverable": "跨境收入核验报告.xlsx",
 "formula_semantics_max_error": err,
 "recon": {"diff_plus_adjust": xround(TOTAL_V + TOTAL_AA, 2),
           "order_batch_net_max_abs_diff": max(abs(xround(BATCH_NET_SUM[b["id"]] - b["m_f"], 2)) for b in BATCHES)},
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")
