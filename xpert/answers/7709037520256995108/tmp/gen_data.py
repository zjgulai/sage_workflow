#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037520256995108 跨境与免税渠道竞品价格专项采集（棉朵BloomBaby）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037520256995108"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 30)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = Decimal
def dec(x): return D(str(x))
def q2(x): return dec(x).quantize(D("0.01"), rounding=ROUND_HALF_UP)
def q6(x): return dec(x).quantize(D("0.000001"), rounding=ROUND_HALF_UP)
def f2(x): return float(q2(x))
def f6(x): return float(q6(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def fmoney(x): return f"{dec(x):,.2f}"
def dt(s): return date.fromisoformat(s)
def sumd(items): return sum(items, D("0.00"))

FX = {
    "CNY": D("1.0000"), "HKD": D("0.9123"), "USD": D("7.0865"),
    "EUR": D("7.7420"), "JPY": D("0.0472"),
}
# 渠道、币种、渠道服务费率、运费折算基准、价格口径、默认卖家、渠道标价系数
CHANNELS = [
    ("跨境平台A", "CNY", D("0.020"), D("0.00"), "未税价", "平台自营", D("1.00")),
    ("跨境平台B", "HKD", D("0.025"), D("12.00"), "未税价", "官方旗舰", D("0.96")),
    ("免税渠道A", "USD", D("0.000"), D("0.00"), "免税价", "免税自营", D("0.88")),
    ("免税渠道B", "EUR", D("0.010"), D("8.00"), "免税价", "免税自营", D("0.92")),
    ("海外直邮", "JPY", D("0.030"), D("35.00"), "未税价", "海外官方直邮", D("1.08")),
]
CHANNEL_MAP = {x[0]: dict(currency=x[1], fee=x[2], ship_rmb=x[3], basis=x[4], seller=x[5], mult=x[6]) for x in CHANNELS}
# SKU、类目、竞品标签、规格文本、标准单位数、标准单位、人民币标价基准
SKUS = [
    ("M1", "进口奶粉", "竞品A", "婴幼儿配方奶粉1段 800g", D("8"), "100g", D("270.00")),
    ("M2", "进口奶粉", "竞品B", "婴幼儿配方奶粉2段 900g", D("9"), "100g", D("340.00")),
    ("M3", "进口奶粉", "竞品C", "幼儿配方奶粉3段 800g", D("8"), "100g", D("380.00")),
    ("D1", "进口纸尿裤", "竞品D", "婴儿纸尿裤S码 68片", D("68"), "片", D("125.00")),
    ("D2", "进口纸尿裤", "竞品E", "婴儿纸尿裤M码 62片", D("62"), "片", D("170.00")),
    ("D3", "进口纸尿裤", "竞品F", "婴儿拉拉裤L码 54片", D("54"), "片", D("210.00")),
    ("W1", "进口洗护", "竞品G", "婴儿洗发沐浴露 500ml", D("5"), "100ml", D("90.00")),
    ("W2", "进口洗护", "竞品H", "婴儿润肤乳 200ml", D("2"), "100ml", D("75.00")),
    ("W3", "进口洗护", "竞品I", "婴儿护臀膏 100ml", D("1"), "100ml", D("55.00")),
]
SKU_MAP = {x[0]: dict(category=x[1], label=x[2], spec=x[3], units=x[4], unit=x[5], base=x[6]) for x in SKUS}
# 类目税率、有效标准单位价下限/上限、价格带三个上界、标准单位
CATS = {
    "进口奶粉": dict(tax=D("0.091"), min=D("18"), max=D("80"), bounds=[D("30"), D("38"), D("48")], unit="100g"),
    "进口纸尿裤": dict(tax=D("0.091"), min=D("0.8"), max=D("6"), bounds=[D("1.8"), D("2.4"), D("3.5")], unit="片"),
    "进口洗护": dict(tax=D("0.131"), min=D("8"), max=D("70"), bounds=[D("17"), D("30"), D("50")], unit="100ml"),
}
CAT_ORDER = ["进口奶粉", "进口纸尿裤", "进口洗护"]
BAND_NAMES = ["低价带", "主流带", "中高端带", "高端带"]
POS_NAMES = ["显著低价", "贴近主流", "中高端", "高端溢价"]
REASON_ORDER = ["重复旧报价", "规格不一致", "无有效库存", "非授权渠道", "价格离群"]

ALTER = {
    ("M2", "海外直邮"): ("price", D("2.5")),
    ("D1", "免税渠道B"): ("price", D("0.25")),
    ("W1", "跨境平台A"): ("price", D("4")),
    ("D2", "跨境平台B"): ("spec", "婴儿纸尿裤L码 62片"),
    ("W2", "跨境平台A"): ("spec", "婴儿润肤乳 400ml"),
    ("M3", "免税渠道B"): ("stock", "缺货"),
    ("D3", "海外直邮"): ("stock", "缺货"),
    ("W3", "跨境平台B"): ("seller", "第三方卖家"),
}
DUP_SPECS = [
    ("M1", "跨境平台A", 31), ("M2", "免税渠道A", 32),
    ("D1", "跨境平台A", 33), ("W1", "跨境平台A", 34),
]

def build_quotes():
    rows = []
    for si, sku in enumerate(SKUS):
        sid = sku[0]
        sm = SKU_MAP[sid]
        for ci, ch in enumerate(CHANNELS):
            cm = CHANNEL_MAP[ch[0]]
            desired = sm["base"] * cm["mult"]
            ship = q2(cm["ship_rmb"] / FX[cm["currency"]])
            price = q2((desired - cm["ship_rmb"]) / FX[cm["currency"]])
            seller, page_spec, stock = cm["seller"], sm["spec"], "有货"
            key = (sid, ch[0])
            if key in ALTER:
                typ, val = ALTER[key]
                if typ == "price": price = q2(price * val)
                elif typ == "spec": page_spec = val
                elif typ == "stock": stock = val
                elif typ == "seller": seller = val
            seq = 101 + si * len(CHANNELS) + ci
            rows.append(dict(sku=sid, channel=ch[0], seller=seller, currency=cm["currency"],
                             list_price=price, shipping=ship, basis=cm["basis"], stock=stock,
                             page_spec=page_spec, seq=seq,
                             day=date(2026, 11, 20) + timedelta(days=(si + ci) % 8),
                             dedupe_key=f"{sid}|{ch[0]}|{seller}"))
    by_key = {(r["sku"], r["channel"]): r for r in rows}
    for n, (sid, ch, seq) in enumerate(DUP_SPECS):
        old = dict(by_key[(sid, ch)])
        old["seq"] = seq
        old["day"] = date(2026, 11, 10) + timedelta(days=n)
        rows.append(old)
    rows.sort(key=lambda r: (r["seq"], r["sku"], r["channel"]))
    for i, r in enumerate(rows, 1):
        r["quote_id"] = f"CQ-{i:03d}"
    return rows

QUOTES = build_quotes()
for q in QUOTES:
    sm, cm, cp = SKU_MAP[q["sku"]], CHANNEL_MAP[q["channel"]], CATS[SKU_MAP[q["sku"]]["category"]]
    q["category"], q["label"], q["canon_spec"] = sm["category"], sm["label"], sm["spec"]
    q["units"], q["standard_unit"] = sm["units"], sm["unit"]
    q["fx"] = FX[q["currency"]]
    q["base_rmb"] = q2((q["list_price"] + q["shipping"]) * q["fx"])
    q["tax_rate"] = cp["tax"]
    q["fee_rate"] = cm["fee"]
    q["tax_rmb"] = q2(q["base_rmb"] * q["tax_rate"]) if q["basis"] == "未税价" else D("0.00")
    q["service_rmb"] = q2(q["base_rmb"] * q["fee_rate"])
    q["landed_rmb"] = q["base_rmb"] + q["tax_rmb"] + q["service_rmb"]
    q["unit_price"] = q6(q["landed_rmb"] / q["units"])
    same = [x["seq"] for x in QUOTES if x["dedupe_key"] == q["dedupe_key"]]
    q["max_seq"] = max(same)
    q["dup_old"] = len(same) > 1 and q["seq"] < q["max_seq"]
    q["spec_ok"] = q["page_spec"] == q["canon_spec"]
    q["stock_ok"] = q["stock"] == "有货"
    if q["channel"] in ("跨境平台A", "跨境平台B"):
        q["auth_ok"] = q["seller"] in ("平台自营", "官方旗舰")
    elif q["channel"] in ("免税渠道A", "免税渠道B"):
        q["auth_ok"] = q["seller"] == "免税自营"
    else:
        q["auth_ok"] = q["seller"] == "海外官方直邮"
    q["price_ok"] = cp["min"] <= q["unit_price"] <= cp["max"]
    if q["dup_old"]: reason = "重复旧报价"
    elif not q["spec_ok"]: reason = "规格不一致"
    elif not q["stock_ok"]: reason = "无有效库存"
    elif not q["auth_ok"]: reason = "非授权渠道"
    elif not q["price_ok"]: reason = "价格离群"
    else: reason = "无"
    q["exclude_reason"] = reason
    q["valid"] = reason == "无"
    q["valid_flag"] = 1 if q["valid"] else 0
    q["amount_diff"] = q["base_rmb"] + q["tax_rmb"] + q["service_rmb"] - q["landed_rmb"]

def median_dec(values):
    vals = sorted(values)
    n = len(vals)
    assert n > 0
    mid = n // 2
    raw = vals[mid] if n % 2 else (vals[mid - 1] + vals[mid]) / D("2")
    return q6(raw)

def band_of(cat, price):
    b = CATS[cat]["bounds"]
    if price < b[0]: return 0
    if price < b[1]: return 1
    if price < b[2]: return 2
    return 3

def position_of(index):
    if index < D("0.90"): return "显著低价"
    if index < D("1.10"): return "贴近主流"
    if index < D("1.30"): return "中高端"
    return "高端溢价"

VALID = [q for q in QUOTES if q["valid"]]
INVALID = [q for q in QUOTES if not q["valid"]]
REASON_CNT = Counter(q["exclude_reason"] for q in INVALID)
assert len(QUOTES) == len(SKUS) * len(CHANNELS) + len(DUP_SPECS)
assert len(VALID) + len(INVALID) == len(QUOTES)
assert sum(REASON_CNT.values()) == len(INVALID)
assert all(REASON_CNT[r] > 0 for r in REASON_ORDER)
assert all(q["amount_diff"] == D("0.00") for q in QUOTES)

CAT_STATS = {}
for cat in CAT_ORDER:
    vals = [q["unit_price"] for q in VALID if q["category"] == cat]
    counts = [0, 0, 0, 0]
    for v in vals: counts[band_of(cat, v)] += 1
    med = median_dec(vals)
    mean = q6(sum(vals, D("0")) / D(len(vals)))
    CAT_STATS[cat] = dict(count=len(vals), min=min(vals), median=med, max=max(vals), mean=mean,
                          bands=counts, dominant=BAND_NAMES[max(range(4), key=lambda i: counts[i])],
                          spread=q6((max(vals) - min(vals)) / med), values=vals)
    assert sum(counts) == len(vals)

SKU_STATS = {}
for sku in SKUS:
    sid, cat = sku[0], sku[1]
    rows = [q for q in VALID if q["sku"] == sid]
    vals = [q["unit_price"] for q in rows]
    med = median_dec(vals)
    idx = q6(med / CAT_STATS[cat]["median"])
    minq = min(rows, key=lambda x: x["unit_price"])
    maxq = max(rows, key=lambda x: x["unit_price"])
    pos = position_of(idx)
    if pos == "显著低价":
        advice = "以该SKU作为跨境价格引流观察对象，重点跟踪免税渠道补货连续性。"
    elif pos == "贴近主流":
        advice = "维持主流价盘跟踪，优先观察跨境平台促销价与免税价差。"
    elif pos == "中高端":
        advice = "按中高端竞品监控，关注税费口径变化对到手价的影响。"
    else:
        advice = "按高端溢价竞品监控，拆分品牌溢价与直邮运费影响。"
    SKU_STATS[sid] = dict(category=cat, label=sku[2], spec=sku[3], count=len(rows), min=min(vals),
                          median=med, max=max(vals), cat_median=CAT_STATS[cat]["median"], index=idx,
                          position=pos, spread=q6((max(vals) - min(vals)) / med),
                          min_channel=minq["channel"], max_channel=maxq["channel"], advice=advice)
    assert len(rows) > 0
POS_CNT = Counter(SKU_STATS[s[0]]["position"] for s in SKUS)
assert sum(POS_CNT.values()) == len(SKUS)

CHANNEL_STATS = {}
for ch in CHANNELS:
    rows = [q for q in QUOTES if q["channel"] == ch[0]]
    ok = [q for q in rows if q["valid"]]
    CHANNEL_STATS[ch[0]] = dict(total=len(rows), valid=len(ok), excluded=len(rows) - len(ok))
    assert CHANNEL_STATS[ch[0]]["valid"] + CHANNEL_STATS[ch[0]]["excluded"] == CHANNEL_STATS[ch[0]]["total"]

def amount_totals(rows):
    return dict(base=sumd(q["base_rmb"] for q in rows), tax=sumd(q["tax_rmb"] for q in rows),
                service=sumd(q["service_rmb"] for q in rows), landed=sumd(q["landed_rmb"] for q in rows),
                diff=sumd(q["amount_diff"] for q in rows))
AMT_ALL, AMT_VALID = amount_totals(QUOTES), amount_totals(VALID)
assert AMT_ALL["diff"] == D("0.00") and AMT_VALID["diff"] == D("0.00")
print(f"quotes={len(QUOTES)} valid={len(VALID)} invalid={len(INVALID)} reasons={dict(REASON_CNT)}")
print("cat_stats=", {c: (CAT_STATS[c]["count"], str(CAT_STATS[c]["median"]), CAT_STATS[c]["bands"]) for c in CAT_ORDER})
print("positions=", dict(POS_CNT), "valid_landed=", fmoney(AMT_VALID["landed"]))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, NUM6, PCT6, INT = '0.00', '0.0000', '0.000000', '0.000000%', '#,##0'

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
    ws = wb.create_sheet(name)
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
    cache_count = len(CACHE)
    if not CACHE: return 0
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
            ve.text = v if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()
    return cache_count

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
def xl_num(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)
def xl_match(value, criteria):
    if isinstance(criteria, str):
        for op in (">=", "<=", "<>", ">", "<"):
            if criteria.startswith(op):
                try: target = float(criteria[len(op):])
                except ValueError: return False
                if not xl_num(value): return False
                if op == ">=": return value >= target
                if op == "<=": return value <= target
                if op == ">": return value > target
                if op == "<": return value < target
                return value != target
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if xl_match(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xl_match(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if xl_match(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xl_match(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def xmaxifs(maxrng, *args):
    vals = flatten(maxrng); ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    picked = [vals[i] for i in range(len(vals)) if all(xl_match(values[i], criterion) for values, criterion in zip(ranges, criteria))]
    return max(picked)
def xminifs(minrng, *args):
    vals = flatten(minrng); ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    picked = [vals[i] for i in range(len(vals)) if all(xl_match(values[i], criterion) for values, criterion in zip(ranges, criteria))]
    return min(picked)
def xmedian(*args):
    vals = sorted(float(v) for v in flatten(args) if xl_num(v))
    n = len(vals)
    if n == 0: raise ValueError("MEDIAN empty range")
    mid = n // 2
    return vals[mid] if n % 2 else (vals[mid - 1] + vals[mid]) / 2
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
    parts, depth, in_string, start, i = [], 0, False, 0, 0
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
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round, 'SUM': lambda *args: sum((float(v) for v in flatten(args) if xl_num(v)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'MIN': lambda *args: min(v for v in flatten(args) if xl_num(v)),
           'MAX': lambda *args: max(v for v in flatten(args) if xl_num(v)),
           'MINIFS': xminifs, 'MAXIFS': xmaxifs, 'MEDIAN': xmedian,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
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
# 附件01：采集任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "采集任务书", f"{ENTITY} · 跨境与免税渠道竞品价格专项采集任务书", ["项目", "内容"], [
    ["采集主体", f"{COMPANY}（品牌：{ENTITY}）零售定价管理工作流"],
    ["采集对象", "进口奶粉、进口纸尿裤、进口洗护三类跨境母婴竞品SKU"],
    ["渠道范围", "跨境平台A、跨境平台B、免税渠道A、免税渠道B、海外直邮五类渠道"],
    ["币种范围", "CNY、HKD、USD、EUR、JPY；统一折算为人民币到手价"],
    ["采集基准", "报价采集序号、采集日期、商品外币价、运费外币、价格口径、库存状态、页面规格文本"],
    ["报告基准日", REPORT_DATE.isoformat()],
    ["输出", "跨境免税竞品价格专项采集报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [24, 112])
sheet_table(wb, "折算与统一口径", f"{ENTITY} · 币种折算与税费口径统一规则", ["口径项", "规则", "说明"], [
    ["人民币基数", "人民币基数=ROUND((商品外币价+运费外币)×汇率,2)", "汇率采用附件04采集期即期折算参数"],
    ["税费", "价格口径=未税价时，税费=ROUND(人民币基数×类目税率,2)；免税价/含税价税费为0", "税费不重复计提"],
    ["渠道服务费", "服务费=ROUND(人民币基数×渠道服务费率,2)", "按渠道参数表执行"],
    ["统一到手价", "统一到手价=人民币基数+税费+服务费", "金额保留2位小数"],
    ["标准单位价", "标准单位价=ROUND(统一到手价÷标准单位数,6)", "奶粉为100g、纸尿裤为片、洗护为100ml"],
    ["报价去重", "整理键=SKU ID+渠道+卖家类型；同键保留采集序号最高记录", "旧序号记录剔除"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位，单位价/指数保留6位", "禁止浮点尾差进入判定"]], [20, 64, 70])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 采集统计闭合口径", ["项目", "口径", "闭合要求"], [
    ["SKU覆盖", "3个类目×3个SKU=9个SKU", "SKU逐项判定合计=9"],
    ["渠道覆盖", "5类渠道全覆盖", "渠道计数合计=报价总数"],
    ["报价闭合", "有效报价+剔除报价=报价总数", "计数差=0"],
    ["异常闭合", "五类剔除原因合计=剔除报价数", "计数差=0"],
    ["价格带闭合", "每个类目四个价格带合计=该类目有效报价数", "计数差=0"],
    ["定位闭合", "四类市场定位合计=SKU数", "计数差=0"],
    ["金额勾稽", "人民币基数+税费+服务费-统一到手价=0", "逐行与合计勾稽差=0.00"]], [20, 58, 58])
wb.save(os.path.join(ATT, "附件01_跨境采集任务书与口径规则.xlsx"))

# 附件02：竞品SKU与渠道主数据
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SKU主数据", f"{ENTITY} · 跨境竞品SKU主数据",
    ["SKU ID", "类目", "竞品标签", "规格文本", "标准单位数", "标准单位", "人民币标价基准"],
    [[s[0], s[1], s[2], s[3], float(s[4]), s[5], float(s[6])] for s in SKUS],
    [12, 14, 12, 34, 14, 12, 16], {5: NUM2, 7: NUM2},
    ["人民币标价基准只用于采集组织与规格核对，不代表采集结果；标准单位数用于单位价统一。"])
sheet_table(wb, "渠道主数据", f"{ENTITY} · 跨境与免税渠道主数据",
    ["渠道", "币种", "渠道服务费率", "运费折算基准人民币", "默认价格口径", "默认卖家类型", "渠道标价系数"],
    [[c[0], c[1], float(c[2]), float(c[3]), c[4], c[5], float(c[6])] for c in CHANNELS],
    [16, 10, 16, 20, 14, 18, 14], {3: PCT6, 4: NUM2, 7: NUM2},
    ["渠道标价系数是采集样本组织参数；实际报价以附件03商品外币价与运费外币为准。"])
sheet_table(wb, "采集整理规则", f"{ENTITY} · 竞品价格采集整理规则", ["项目", "规则"], [
    ["SKU映射", "报价明细通过SKU ID关联SKU主数据，类目、规格、标准单位数不得手工改派"],
    ["整理键", "SKU ID+渠道+卖家类型拼接为整理键，用于同渠道同卖家重复报价识别"],
    ["采集序号", "同一整理键下采集序号越高代表越新的页面采集结果"],
    ["页面规格", "页面规格文本须与SKU主数据规格文本完全一致"],
    ["库存状态", "只有库存状态=有货的报价可进入有效价格统计"],
    ["授权口径", "跨境平台仅接受平台自营/官方旗舰；免税渠道仅接受免税自营；海外直邮仅接受海外官方直邮"]], [18, 112])
wb.save(os.path.join(ATT, "附件02_竞品SKU与渠道主数据.xlsx"))

# 附件03：跨境免税报价明细
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "报价明细", f"{ENTITY} · 跨境与免税渠道竞品报价明细",
    ["报价ID", "SKU ID", "渠道", "卖家类型", "币种", "商品外币价", "运费外币", "价格口径", "库存状态", "页面规格文本", "采集序号", "采集日期", "整理键"],
    [[q["quote_id"], q["sku"], q["channel"], q["seller"], q["currency"], float(q["list_price"]), float(q["shipping"]),
      q["basis"], q["stock"], q["page_spec"], q["seq"], q["day"], q["dedupe_key"]] for q in QUOTES],
    [12, 10, 14, 16, 8, 14, 12, 12, 12, 34, 12, 14, 42],
    {6: NUM2, 7: NUM2, 11: INT, 12: "yyyy-mm-dd"},
    ["本表为原始采集明细：不含折算结果、有效性判定、剔除原因或统计结论。"])
sheet_table(wb, "字段说明", f"{ENTITY} · 报价字段说明", ["字段", "说明"], [
    ["商品外币价", "页面展示的商品本体价格，币种以币种列为准"],
    ["运费外币", "页面展示或渠道规则明示的单件运费，币种与商品外币价一致"],
    ["价格口径", "未税价需按类目税率补提税费；免税价与含税价不重复补提"],
    ["库存状态", "有货才可进入有效报价；缺货报价保留为剔除证据"],
    ["页面规格文本", "用于与SKU主数据规格文本核对"],
    ["整理键", "SKU ID、渠道、卖家类型组成的采集整理键"]], [18, 112])
wb.save(os.path.join(ATT, "附件03_跨境免税报价明细.xlsx"))

# 附件04：汇率税费与渠道参数
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "汇率参数", f"{ENTITY} · 采集期币种折算参数", ["币种", "兑人民币汇率", "参数日期", "用途"],
    [[cur, float(rate), REPORT_DATE, "外币报价折算人民币基数"] for cur, rate in FX.items()],
    [10, 16, 14, 48], {2: NUM4, 3: "yyyy-mm-dd"})
sheet_table(wb, "类目税费与价格带", f"{ENTITY} · 类目税率、有效区间与价格带参数",
    ["类目", "类目税率", "有效单位价下限", "有效单位价上限", "低价带上界", "主流带上界", "中高端带上界", "标准单位"],
    [[cat, float(CATS[cat]["tax"]), float(CATS[cat]["min"]), float(CATS[cat]["max"]),
      float(CATS[cat]["bounds"][0]), float(CATS[cat]["bounds"][1]), float(CATS[cat]["bounds"][2]), CATS[cat]["unit"]] for cat in CAT_ORDER],
    [14, 12, 16, 16, 14, 14, 16, 12], {2: PCT6, 3: NUM6, 4: NUM6, 5: NUM6, 6: NUM6, 7: NUM6},
    ["价格带按左闭右开解释：低价带<第一上界；主流带≥第一上界且<第二上界；中高端带≥第二上界且<第三上界；高端带≥第三上界。"])
sheet_table(wb, "渠道费率参数", f"{ENTITY} · 渠道服务费率参数", ["渠道", "服务费率", "默认价格口径", "默认卖家类型"],
    [[c[0], float(c[2]), c[4], c[5]] for c in CHANNELS],
    [16, 14, 14, 20], {2: PCT6})
sheet_table(wb, "计算规则", f"{ENTITY} · 折算公式参数说明", ["步骤", "公式", "舍入"], [
    ["人民币基数", "(商品外币价+运费外币)×汇率", "ROUND_HALF_UP保留2位"],
    ["税费", "未税价：人民币基数×类目税率；其他口径：0", "ROUND_HALF_UP保留2位"],
    ["服务费", "人民币基数×渠道服务费率", "ROUND_HALF_UP保留2位"],
    ["统一到手价", "人民币基数+税费+服务费", "保留2位"],
    ["标准单位价", "统一到手价÷标准单位数", "ROUND_HALF_UP保留6位"]], [16, 66, 30])
wb.save(os.path.join(ATT, "附件04_汇率税费与渠道参数.xlsx"))

# 附件05：异常报价识别与价格带规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "异常规则矩阵", f"{ENTITY} · 异常报价识别与剔除规则矩阵", ["优先级", "剔除原因", "触发规则", "处理动作"], [
    [1, "重复旧报价", "同一整理键存在多条报价，且当前记录采集序号低于同键最高序号", "剔除旧报价，仅保留最新采集"],
    [2, "规格不一致", "页面规格文本与SKU主数据规格文本不完全一致", "剔除并回查SKU映射"],
    [3, "无有效库存", "库存状态不等于有货", "剔除并进入补货观察"],
    [4, "非授权渠道", "卖家类型不符合该渠道授权卖家口径", "剔除并标记渠道风险"],
    [5, "价格离群", "标准单位价低于类目有效下限或高于类目有效上限", "剔除并复核页面是否存在套装/拆分/错价"]],
    [10, 16, 72, 46], {1: INT}, ["优先级按1→5执行；同一报价只计入首个命中的剔除原因。"])
sheet_table(wb, "授权卖家矩阵", f"{ENTITY} · 渠道授权卖家口径", ["渠道", "允许卖家类型", "不允许情形"], [
    ["跨境平台A", "平台自营、官方旗舰", "第三方卖家或无授权店铺"],
    ["跨境平台B", "平台自营、官方旗舰", "第三方卖家或无授权店铺"],
    ["免税渠道A", "免税自营", "非免税经营主体"],
    ["免税渠道B", "免税自营", "非免税经营主体"],
    ["海外直邮", "海外官方直邮", "个人代购或第三方转运"]], [16, 42, 46])
sheet_table(wb, "价格带与定位规则", f"{ENTITY} · 价格带与市场定位判定规则", ["规则项", "判定规则", "说明"], [
    ["价格带", "各类目按附件04三个上界划分低价带/主流带/中高端带/高端带", "左闭右开，最高档含第三上界"],
    ["类目中位数", "仅使用有效报价的标准单位价计算", "剔除报价不得进入中位数"],
    ["SKU中位数", "仅使用该SKU有效报价的标准单位价计算", "同一SKU跨渠道比较"],
    ["价格指数", "价格指数=ROUND(SKU中位数÷类目有效报价中位数,6)", "分母用MAX(类目中位数,1)保护"],
    ["显著低价", "价格指数<0.90", "低于类目主流价格"],
    ["贴近主流", "0.90≤价格指数<1.10", "贴近类目主流价格"],
    ["中高端", "1.10≤价格指数<1.30", "高于主流但未达高端溢价"],
    ["高端溢价", "价格指数≥1.30", "显著高于类目主流价格"]], [18, 72, 48])
wb.save(os.path.join(ATT, "附件05_异常报价识别与价格带规则.xlsx"))

# ---------- deliverable ----------
QCOUNT = len(QUOTES)
SKU_SNAP_START = 6
SKU_SNAP_END = SKU_SNAP_START + len(SKUS) - 1
QUOTE_SNAP_START = 19
QUOTE_SNAP_END = QUOTE_SNAP_START + QCOUNT - 1
FX_SNAP_START = 72
FX_SNAP_END = FX_SNAP_START + len(FX) - 1
CAT_SNAP_START = 81
CAT_SNAP_END = CAT_SNAP_START + len(CAT_ORDER) - 1
CHAN_SNAP_START = 88
CHAN_SNAP_END = CHAN_SNAP_START + len(CHANNELS) - 1
SNAP = "'采集说明'"
SKU_TABLE = f"{SNAP}!$A${SKU_SNAP_START}:$H${SKU_SNAP_END}"
FX_TABLE = f"{SNAP}!$A${FX_SNAP_START}:$B${FX_SNAP_END}"
CAT_TABLE = f"{SNAP}!$A${CAT_SNAP_START}:$H${CAT_SNAP_END}"
CHAN_TABLE = f"{SNAP}!$A${CHAN_SNAP_START}:$B${CHAN_SNAP_END}"
CALC_START = 4
CALC_END = CALC_START + QCOUNT - 1
CALC = "'有效报价清洗核算'"
MATRIX = "'价格矩阵底稿'"
BAND = "'价格带统计'"
SKUSHEET = "'SKU市场定位判定'"

def numtxt(x):
    s = format(dec(x), 'f')
    return s.rstrip('0').rstrip('.') if '.' in s else s

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "采集结论总览"
ws.cell(1, 1, f"{ENTITY} · 跨境与免税渠道竞品价格专项采集报告").font = TF; ws.merge_cells("A1:C1")
params = [
    (3, "报告基准日", REPORT_DATE, "yyyy-mm-dd"), (4, "SKU数", len(SKUS), INT),
    (5, "渠道数", len(CHANNELS), INT), (6, "类目数", len(CAT_ORDER), INT), (7, "币种数", len(FX), INT),
    (8, "金额精度", 2, INT), (9, "显著低价上限", 0.90, NUM6), (10, "贴近主流上限", 1.10, NUM6),
    (11, "中高端上限", 1.30, NUM6), (12, "单位价精度", 6, INT), (13, "剔除规则数", len(REASON_ORDER), INT),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1): put(ws, 17, j, h, bold=True, fill=HDR)
qid_rng = f"{CALC}!A{CALC_START}:A{CALC_END}"
valid_rng = f"{CALC}!AE{CALC_START}:AE{CALC_END}"
reason_rng = f"{CALC}!AD{CALC_START}:AD{CALC_END}"
unit_rng = f"{CALC}!W{CALC_START}:W{CALC_END}"
cat_rng = f"{CALC}!C{CALC_START}:C{CALC_END}"
landed_rng = f"{CALC}!U{CALC_START}:U{CALC_END}"
base_rng = f"{CALC}!P{CALC_START}:P{CALC_END}"
tax_rng = f"{CALC}!S{CALC_START}:S{CALC_END}"
fee_rng = f"{CALC}!T{CALC_START}:T{CALC_END}"
overview_rows = [
    ("采集报价总数", (f"=COUNTA({qid_rng})", len(QUOTES)), INT, "附件03报价明细"),
    ("有效报价数", (f"=SUM({valid_rng})", len(VALID)), INT, "剔除原因=无"),
    ("剔除报价数", (f"=COUNTIF({valid_rng},0)", len(INVALID)), INT, "五类异常剔除"),
    ("计数闭合差异", (f"=ROUND(B18-B19-B20,0)", 0), INT, "总数-有效-剔除"),
    ("SKU覆盖数", (f"=COUNTA({SKUSHEET}!A4:A12)", len(SKUS)), INT, "3类目×3SKU"),
    ("类目覆盖数", (f"=COUNTA({BAND}!A4:A6)", len(CAT_ORDER)), INT, "进口三类"),
    ("渠道覆盖数", (f"=COUNTA({SNAP}!A{CHAN_SNAP_START}:A{CHAN_SNAP_END})", len(CHANNELS)), INT, "跨境+免税+直邮"),
    ("币种覆盖数", (f"=COUNTA({SNAP}!A{FX_SNAP_START}:A{FX_SNAP_END})", len(FX)), INT, "五种币种"),
    ("重复旧报价", (f'=COUNTIF({reason_rng},"重复旧报价")', REASON_CNT["重复旧报价"]), INT, "同键旧序号"),
    ("规格不一致", (f'=COUNTIF({reason_rng},"规格不一致")', REASON_CNT["规格不一致"]), INT, "页面规格≠主数据"),
    ("无有效库存", (f'=COUNTIF({reason_rng},"无有效库存")', REASON_CNT["无有效库存"]), INT, "库存状态异常"),
    ("非授权渠道", (f'=COUNTIF({reason_rng},"非授权渠道")', REASON_CNT["非授权渠道"]), INT, "卖家授权不符"),
    ("价格离群", (f'=COUNTIF({reason_rng},"价格离群")', REASON_CNT["价格离群"]), INT, "超出有效区间"),
    ("剔除原因合计", ("=SUM(B26:B30)", len(INVALID)), INT, "五类互斥合计"),
    ("奶粉有效报价数", (f"={BAND}!B4", CAT_STATS["进口奶粉"]["count"]), INT, "价格带统计"),
    ("奶粉单位价中位数", (f"={BAND}!D4", float(CAT_STATS["进口奶粉"]["median"])), NUM6, "元/100g"),
    ("纸尿裤有效报价数", (f"={BAND}!B5", CAT_STATS["进口纸尿裤"]["count"]), INT, "价格带统计"),
    ("纸尿裤单位价中位数", (f"={BAND}!D5", float(CAT_STATS["进口纸尿裤"]["median"])), NUM6, "元/片"),
    ("洗护有效报价数", (f"={BAND}!B6", CAT_STATS["进口洗护"]["count"]), INT, "价格带统计"),
    ("洗护单位价中位数", (f"={BAND}!D6", float(CAT_STATS["进口洗护"]["median"])), NUM6, "元/100ml"),
    ("显著低价SKU", (f'=COUNTIF({SKUSHEET}!K4:K12,"显著低价")', POS_CNT["显著低价"]), INT, "市场定位"),
    ("贴近主流SKU", (f'=COUNTIF({SKUSHEET}!K4:K12,"贴近主流")', POS_CNT["贴近主流"]), INT, "市场定位"),
    ("中高端SKU", (f'=COUNTIF({SKUSHEET}!K4:K12,"中高端")', POS_CNT["中高端"]), INT, "市场定位"),
    ("高端溢价SKU", (f'=COUNTIF({SKUSHEET}!K4:K12,"高端溢价")', POS_CNT["高端溢价"]), INT, "市场定位"),
    ("定位合计", ("=SUM(B38:B41)", len(SKUS)), INT, "四类互斥合计"),
    ("有效到手金额合计", (f"=SUMIFS({landed_rng},{valid_rng},1)", float(AMT_VALID["landed"])), NUM2, "仅有效报价"),
    ("金额勾稽差", (f"=ROUND(SUMIFS({base_rng},{valid_rng},1)+SUMIFS({tax_rng},{valid_rng},1)+SUMIFS({fee_rng},{valid_rng},1)-SUMIFS({landed_rng},{valid_rng},1),2)", 0.0), NUM2, "基数+税费+服务费-到手价"),
]
OV_ROW = {}
for i, (name, fv, fmt, note) in enumerate(overview_rows, 18):
    OV_ROW[name] = i
    put(ws, i, 1, name); put(ws, i, 2, fv, fmt=fmt); put(ws, i, 3, note)
autowidth(ws, [28, 20, 58]); wrap_all(ws, 1); ws.freeze_panes = "A17"

# 有效报价清洗核算（A-N为原始采集字段，O-AE为公式核算字段）
ws = wb.create_sheet("有效报价清洗核算")
ch_headers = ["报价ID", "SKU ID", "类目", "竞品标签", "渠道", "卖家类型", "币种", "商品外币价", "运费外币", "价格口径", "库存状态", "页面规格文本", "采集序号", "整理键", "汇率", "人民币基数", "类目税率", "渠道费率", "税费人民币", "服务费人民币", "统一到手价", "标准单位数", "标准单位价", "同键最高序号", "重复核验", "规格核验", "库存核验", "授权核验", "价格离群核验", "剔除原因", "有效标记"]
ws.cell(1, 1, f"{ENTITY} · 跨境免税报价清洗与币种税费统一核算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_headers))
for j, h in enumerate(ch_headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
key_rng = f"{SNAP}!$M${QUOTE_SNAP_START}:$M${QUOTE_SNAP_END}"
seq_snap_rng = f"{SNAP}!$K${QUOTE_SNAP_START}:$K${QUOTE_SNAP_END}"
calc_row_map = {}
for i, q in enumerate(QUOTES):
    row = CALC_START + i; sr = QUOTE_SNAP_START + i; calc_row_map[q["quote_id"]] = row
    raw = [q["quote_id"], q["sku"], q["category"], q["label"], q["channel"], q["seller"], q["currency"],
           float(q["list_price"]), float(q["shipping"]), q["basis"], q["stock"], q["page_spec"], q["seq"], q["dedupe_key"]]
    raw_fmts = {8: NUM2, 9: NUM2, 13: INT}
    for j, v in enumerate(raw, 1): put(ws, row, j, v, fmt=raw_fmts.get(j))
    authf = (f'=IF(OR(AND(E{row}="跨境平台A",OR(F{row}="平台自营",F{row}="官方旗舰")),'
             f'AND(E{row}="跨境平台B",OR(F{row}="平台自营",F{row}="官方旗舰")),'
             f'AND(E{row}="免税渠道A",F{row}="免税自营"),AND(E{row}="免税渠道B",F{row}="免税自营"),'
             f'AND(E{row}="海外直邮",F{row}="海外官方直邮")),"通过","非授权渠道")')
    formulae = [
        (15, (f'=VLOOKUP(G{row},{FX_TABLE},2,FALSE)', float(q["fx"])), NUM4),
        (16, (f'=ROUND((H{row}+I{row})*O{row},2)', float(q["base_rmb"])), NUM2),
        (17, (f'=VLOOKUP(C{row},{CAT_TABLE},2,FALSE)', float(q["tax_rate"])), PCT6),
        (18, (f'=VLOOKUP(E{row},{CHAN_TABLE},2,FALSE)', float(q["fee_rate"])), PCT6),
        (19, (f'=IF(J{row}="未税价",ROUND(P{row}*Q{row},2),0)', float(q["tax_rmb"])), NUM2),
        (20, (f'=ROUND(P{row}*R{row},2)', float(q["service_rmb"])), NUM2),
        (21, (f'=ROUND(P{row}+S{row}+T{row},2)', float(q["landed_rmb"])), NUM2),
        (22, (f'=VLOOKUP(B{row},{SKU_TABLE},5,FALSE)', float(q["units"])), NUM2),
        (23, (f'=ROUND(U{row}/MAX(V{row},1),6)', float(q["unit_price"])), NUM6),
        (24, (f'=MAXIFS({seq_snap_rng},{key_rng},N{row})', q["max_seq"]), INT),
        (25, (f'=IF(AND(COUNTIFS({key_rng},N{row})>1,M{row}<X{row}),"重复旧报价","通过")', "重复旧报价" if q["dup_old"] else "通过"), None),
        (26, (f'=IF(L{row}=VLOOKUP(B{row},{SKU_TABLE},4,FALSE),"通过","规格不一致")', "通过" if q["spec_ok"] else "规格不一致"), None),
        (27, (f'=IF(K{row}="有货","通过","无有效库存")', "通过" if q["stock_ok"] else "无有效库存"), None),
        (28, (authf, "通过" if q["auth_ok"] else "非授权渠道"), None),
        (29, (f'=IF(OR(W{row}<VLOOKUP(C{row},{CAT_TABLE},3,FALSE),W{row}>VLOOKUP(C{row},{CAT_TABLE},4,FALSE)),"价格离群","通过")', "通过" if q["price_ok"] else "价格离群"), None),
        (30, (f'=IF(Y{row}<>"通过",Y{row},IF(Z{row}<>"通过",Z{row},IF(AA{row}<>"通过",AA{row},IF(AB{row}<>"通过",AB{row},IF(AC{row}<>"通过",AC{row},"无")))))', q["exclude_reason"]), None),
        (31, (f'=IF(AD{row}="无",1,0)', q["valid_flag"]), INT),
    ]
    for col, fv, fmt in formulae: put(ws, row, col, fv, fmt=fmt)
autowidth(ws, [12, 10, 14, 12, 14, 16, 8, 13, 12, 12, 12, 34, 12, 42, 10, 14, 12, 12, 14, 14, 14, 12, 14, 14, 14, 14, 14, 14, 14, 16, 10])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 价格矩阵底稿：类目与SKU中位数计算的显式矩阵
ws = wb.create_sheet("价格矩阵底稿")
cat_matrix_cols = {cat: get_column_letter(6 + i) for i, cat in enumerate(CAT_ORDER)}
sku_matrix_cols = {s[0]: get_column_letter(9 + i) for i, s in enumerate(SKUS)}
mh = ["报价ID", "SKU ID", "类目", "有效标记", "标准单位价"] + [f"{c}有效价" for c in CAT_ORDER] + [f"{s[0]}有效价" for s in SKUS]
ws.cell(1, 1, f"{ENTITY} · 有效价格矩阵底稿（类目/SKU中位数辅助计算）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, q in enumerate(QUOTES):
    row = CALC_START + i
    base = [q["quote_id"], q["sku"], q["category"], q["valid_flag"], float(q["unit_price"])]
    for j, v in enumerate(base, 1): put(ws, row, j, v, fmt=NUM6 if j == 5 else INT if j == 4 else None)
    for cat, col in cat_matrix_cols.items():
        val = float(q["unit_price"]) if q["valid"] and q["category"] == cat else ""
        put(ws, row, openpyxl.utils.column_index_from_string(col),
            (f'=IF(AND($D{row}=1,$C{row}="{cat}"),$E{row},"")', val), fmt=NUM6)
    for sid, col in sku_matrix_cols.items():
        val = float(q["unit_price"]) if q["valid"] and q["sku"] == sid else ""
        put(ws, row, openpyxl.utils.column_index_from_string(col),
            (f'=IF(AND($D{row}=1,$B{row}="{sid}"),$E{row},"")', val), fmt=NUM6)
autowidth(ws, [12, 10, 14, 10, 14] + [16] * (len(CAT_ORDER) + len(SKUS))); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 价格带统计
ws = wb.create_sheet("价格带统计")
bh = ["类目", "有效报价数", "最低单位价", "单位价中位数", "最高单位价", "单位价均值", "低价带", "主流带", "中高端带", "高端带", "价格带合计", "闭合差异", "主导价格带", "价差/中位数"]
ws.cell(1, 1, f"{ENTITY} · 跨境竞品价格带统计与中位数计算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bh))
for j, h in enumerate(bh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
sku_calc_rng = f"{CALC}!B{CALC_START}:B{CALC_END}"
for idx, cat in enumerate(CAT_ORDER):
    row = 4 + idx; st = CAT_STATS[cat]; cp = CATS[cat]; b = cp["bounds"]
    mc = cat_matrix_cols[cat]
    mrange = f"{MATRIX}!${mc}${CALC_START}:${mc}${CALC_END}"
    b1, b2, b3 = (numtxt(x) for x in b)
    vals = [
        cat,
        (f'=COUNTIFS({cat_rng},$A{row},{valid_rng},1)', st["count"]),
        (f'=MINIFS({unit_rng},{cat_rng},$A{row},{valid_rng},1)', float(st["min"])),
        (f'=ROUND(MEDIAN({mrange}),6)', float(st["median"])),
        (f'=MAXIFS({unit_rng},{cat_rng},$A{row},{valid_rng},1)', float(st["max"])),
        (f'=ROUND(SUMIFS({unit_rng},{cat_rng},$A{row},{valid_rng},1)/MAX(B{row},1),6)', float(st["mean"])),
        (f'=COUNTIFS({cat_rng},$A{row},{valid_rng},1,{unit_rng},"<{b1}")', st["bands"][0]),
        (f'=COUNTIFS({cat_rng},$A{row},{valid_rng},1,{unit_rng},">={b1}",{unit_rng},"<{b2}")', st["bands"][1]),
        (f'=COUNTIFS({cat_rng},$A{row},{valid_rng},1,{unit_rng},">={b2}",{unit_rng},"<{b3}")', st["bands"][2]),
        (f'=COUNTIFS({cat_rng},$A{row},{valid_rng},1,{unit_rng},">={b3}")', st["bands"][3]),
        (f'=SUM(G{row}:J{row})', sum(st["bands"])),
        (f'=ROUND(B{row}-K{row},0)', 0),
        (f'=IF(G{row}=MAX(G{row}:J{row}),"低价带",IF(H{row}=MAX(G{row}:J{row}),"主流带",IF(I{row}=MAX(G{row}:J{row}),"中高端带","高端带")))', st["dominant"]),
        (f'=ROUND((E{row}-C{row})/MAX(D{row},1),6)', float(st["spread"])),
    ]
    fmts = {2: INT, 3: NUM6, 4: NUM6, 5: NUM6, 6: NUM6, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 14: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
# 渠道覆盖辅助统计
start = 10
put(ws, start - 1, 1, "渠道覆盖核验", bold=True); ws.merge_cells(start_row=start - 1, start_column=1, end_row=start - 1, end_column=5)
for j, h in enumerate(["渠道", "采集报价数", "有效报价数", "剔除报价数", "覆盖闭合差异"], 1): put(ws, start, j, h, bold=True, fill=HDR)
for i, ch in enumerate(CHANNELS, start + 1):
    cst = CHANNEL_STATS[ch[0]]
    put(ws, i, 1, ch[0])
    put(ws, i, 2, (f'=COUNTIF({CALC}!$E${CALC_START}:$E${CALC_END},A{i})', cst["total"]), fmt=INT)
    put(ws, i, 3, (f'=COUNTIFS({CALC}!$E${CALC_START}:$E${CALC_END},A{i},{valid_rng},1)', cst["valid"]), fmt=INT)
    put(ws, i, 4, (f'=COUNTIFS({CALC}!$E${CALC_START}:$E${CALC_END},A{i},{valid_rng},0)', cst["excluded"]), fmt=INT)
    put(ws, i, 5, (f'=ROUND(B{i}-C{i}-D{i},0)', 0), fmt=INT)
autowidth(ws, [16, 13, 14, 14, 14, 14, 11, 11, 12, 11, 12, 12, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# SKU市场定位判定
ws = wb.create_sheet("SKU市场定位判定")
sh = ["SKU ID", "类目", "竞品标签", "规格文本", "有效报价数", "最低单位价", "SKU中位数", "最高单位价", "类目中位数", "价格指数", "市场定位", "价差/中位数", "最低有效渠道", "最高有效渠道", "定价策略输入"]
ws.cell(1, 1, f"{ENTITY} · 进口母婴竞品市场定位判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sh))
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
for idx, sku in enumerate(SKUS):
    row = 4 + idx; sid = sku[0]; st = SKU_STATS[sid]; mc = sku_matrix_cols[sid]
    mrange = f"{MATRIX}!${mc}${CALC_START}:${mc}${CALC_END}"
    posf = (f'=IF(J{row}<\'采集结论总览\'!$B$9,"显著低价",IF(J{row}<\'采集结论总览\'!$B$10,"贴近主流",'
            f'IF(J{row}<\'采集结论总览\'!$B$11,"中高端","高端溢价")))')
    vals = [
        sid, st["category"], st["label"], st["spec"],
        (f'=COUNTIFS({sku_calc_rng},$A{row},{valid_rng},1)', st["count"]),
        (f'=MINIFS({unit_rng},{sku_calc_rng},$A{row},{valid_rng},1)', float(st["min"])),
        (f'=ROUND(MEDIAN({mrange}),6)', float(st["median"])),
        (f'=MAXIFS({unit_rng},{sku_calc_rng},$A{row},{valid_rng},1)', float(st["max"])),
        (f'=VLOOKUP(B{row},{BAND}!$A$4:$D$6,4,FALSE)', float(st["cat_median"])),
        (f'=ROUND(G{row}/MAX(I{row},1),6)', float(st["index"])),
        (posf, st["position"]),
        (f'=ROUND((H{row}-F{row})/MAX(G{row},1),6)', float(st["spread"])),
        st["min_channel"], st["max_channel"], st["advice"],
    ]
    fmts = {5: INT, 6: NUM6, 7: NUM6, 8: NUM6, 9: NUM6, 10: NUM6, 12: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 15, 1, "定位分布校验", bold=True); ws.merge_cells("A15:E15")
for j, h in enumerate(["定位", "SKU数", "校验", "规则", ""], 1): put(ws, 16, j, h, bold=True, fill=HDR)
for i, pos in enumerate(POS_NAMES, 17):
    put(ws, i, 1, pos)
    put(ws, i, 2, (f'=COUNTIF(K4:K12,"{pos}")', POS_CNT[pos]), fmt=INT)
    put(ws, i, 3, (f'=IF(COUNTA(A4:A12)=9,"通过","失败")', "通过"))
    put(ws, i, 4, "价格指数阈值见附件05")
autowidth(ws, [10, 14, 12, 34, 12, 14, 14, 14, 14, 12, 12, 14, 16, 16, 58]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 异常报价识别剔除
ws = wb.create_sheet("异常报价识别剔除")
ah = ["报价ID", "SKU ID", "类目", "渠道", "卖家类型", "标准单位价", "剔除原因", "复核动作"]
ws.cell(1, 1, f"{ENTITY} · 异常报价识别与剔除清单").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ah))
for j, h in enumerate(ah, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ACTION = {
    "重复旧报价": "剔除旧序号记录，保留同整理键最新采集报价。",
    "规格不一致": "剔除并回查SKU映射，防止套装或规格错配进入价格带。",
    "无有效库存": "剔除本次价格统计，纳入补货观察清单。",
    "非授权渠道": "剔除并标记渠道授权风险，后续采集过滤该卖家。",
    "价格离群": "剔除并复核是否存在套装拆分、错价或运费异常。",
}
for i, q in enumerate(INVALID):
    row = 4 + i; cr = calc_row_map[q["quote_id"]]
    vals = [
        (f"={CALC}!A{cr}", q["quote_id"]), (f"={CALC}!B{cr}", q["sku"]), (f"={CALC}!C{cr}", q["category"]),
        (f"={CALC}!E{cr}", q["channel"]), (f"={CALC}!F{cr}", q["seller"]), (f"={CALC}!W{cr}", float(q["unit_price"])),
        (f"={CALC}!AD{cr}", q["exclude_reason"]), ACTION[q["exclude_reason"]],
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM6 if j == 6 else None)
autowidth(ws, [12, 10, 14, 14, 16, 14, 16, 66]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 采集说明（原始输入快照；公式引用的数据底稿）
ws = wb.create_sheet("采集说明")
ws.cell(1, 1, f"{ENTITY} · 跨境免税竞品价格采集底稿快照").font = TF; ws.merge_cells("A1:M1")
ws.cell(3, 1, "本表复制附件02~04的原始输入：SKU快照（行6-14）、报价快照（行19-67）、汇率快照（行72-76）、类目参数（行81-83）、渠道参数（行88-92）。有效性判定与统计结果不在本表预设。").font = NF
ws.merge_cells("A3:M3"); ws.row_dimensions[3].height = 32
sku_headers = ["SKU ID", "类目", "竞品标签", "规格文本", "标准单位数", "标准单位", "人民币标价基准", "采集批次"]
for j, h in enumerate(sku_headers, 1): put(ws, 5, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS, SKU_SNAP_START):
    vals = [s[0], s[1], s[2], s[3], float(s[4]), s[5], float(s[6]), "2026-11跨境专项"]
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=NUM2 if j in (5, 7) else None)
ws.cell(16, 1, "报价快照").font = HF
qh = ["报价ID", "SKU ID", "渠道", "卖家类型", "币种", "商品外币价", "运费外币", "价格口径", "库存状态", "页面规格文本", "采集序号", "采集日期", "整理键"]
for j, h in enumerate(qh, 1): put(ws, 18, j, h, bold=True, fill=HDR)
for i, q in enumerate(QUOTES, QUOTE_SNAP_START):
    vals = [q["quote_id"], q["sku"], q["channel"], q["seller"], q["currency"], float(q["list_price"]), float(q["shipping"]),
            q["basis"], q["stock"], q["page_spec"], q["seq"], q["day"], q["dedupe_key"]]
    fmts = {6: NUM2, 7: NUM2, 11: INT, 12: "yyyy-mm-dd"}
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=fmts.get(j))
ws.cell(69, 1, "汇率快照").font = HF
for j, h in enumerate(["币种", "兑人民币汇率", "参数日期"], 1): put(ws, 71, j, h, bold=True, fill=HDR)
for i, (cur, rate) in enumerate(FX.items(), FX_SNAP_START):
    for j, v in enumerate([cur, float(rate), REPORT_DATE], 1): put(ws, i, j, v, fmt=NUM4 if j == 2 else "yyyy-mm-dd" if j == 3 else None)
ws.cell(78, 1, "类目税费、有效区间与价格带参数").font = HF
for j, h in enumerate(["类目", "类目税率", "有效下限", "有效上限", "低价带上界", "主流带上界", "中高端带上界", "标准单位"], 1): put(ws, 80, j, h, bold=True, fill=HDR)
for i, cat in enumerate(CAT_ORDER, CAT_SNAP_START):
    cp = CATS[cat]
    vals = [cat, float(cp["tax"]), float(cp["min"]), float(cp["max"]), float(cp["bounds"][0]), float(cp["bounds"][1]), float(cp["bounds"][2]), cp["unit"]]
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=PCT6 if j == 2 else NUM6 if j in (3, 4, 5, 6, 7) else None)
ws.cell(85, 1, "渠道费率参数").font = HF
for j, h in enumerate(["渠道", "服务费率", "默认价格口径", "默认卖家类型", "运费折算基准人民币"], 1): put(ws, 87, j, h, bold=True, fill=HDR)
for i, c in enumerate(CHANNELS, CHAN_SNAP_START):
    vals = [c[0], float(c[2]), c[4], c[5], float(c[3])]
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=PCT6 if j == 2 else NUM2 if j == 5 else None)
notes = [
    "去重口径：整理键相同的报价只保留采集序号最高记录；旧序号记录为重复旧报价。",
    "授权口径：跨境平台仅平台自营/官方旗舰；免税渠道仅免税自营；海外直邮仅海外官方直邮。",
    "价格口径：未税价补提类目税费；免税价与含税价不重复补提。",
    "统计口径：只有剔除原因=无的有效报价进入价格带、中位数与市场定位计算。",
]
for k, n in enumerate(notes, 95):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=8)
autowidth(ws, [12, 10, 14, 34, 12, 10, 16, 14, 12, 34, 12, 14, 42]); wrap_all(ws, 1); ws.freeze_panes = "A18"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 采集统计闭合与勾稽核验").font = TF; ws.merge_cells("A1:D1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
vr = lambda name: f"'采集结论总览'!B{OV_ROW[name]}"
checks = [
    ("SKU主数据行数", (f"=COUNTA({SNAP}!A{SKU_SNAP_START}:A{SKU_SNAP_END})", len(SKUS)), len(SKUS), INT, "3类目×3SKU"),
    ("报价快照行数", (f"=COUNTA({SNAP}!A{QUOTE_SNAP_START}:A{QUOTE_SNAP_END})", len(QUOTES)), len(QUOTES), INT, "45条当前报价+4条重复旧报价"),
    ("清洗核算行数", (f"=COUNTA({qid_rng})", len(QUOTES)), len(QUOTES), INT, "报价清洗逐行核算"),
    ("有效报价数", (f"={vr('有效报价数')}", len(VALID)), len(VALID), INT, "剔除原因=无"),
    ("剔除报价数", (f"={vr('剔除报价数')}", len(INVALID)), len(INVALID), INT, "五类剔除原因"),
    ("有效剔除闭合差异", (f"=ROUND({vr('采集报价总数')}-{vr('有效报价数')}-{vr('剔除报价数')},0)", 0), 0, INT, "总数=有效+剔除"),
    ("剔除原因闭合差异", (f"=ROUND({vr('剔除原因合计')}-{vr('剔除报价数')},0)", 0), 0, INT, "五类原因=剔除数"),
    ("奶粉价格带闭合", (f"={BAND}!L4", 0), 0, INT, "四带合计=有效数"),
    ("纸尿裤价格带闭合", (f"={BAND}!L5", 0), 0, INT, "四带合计=有效数"),
    ("洗护价格带闭合", (f"={BAND}!L6", 0), 0, INT, "四带合计=有效数"),
    ("定位合计闭合差异", (f"=ROUND({vr('定位合计')}-{len(SKUS)},0)", 0), 0, INT, "四类定位=9个SKU"),
    ("有效金额勾稽差", (f"={vr('金额勾稽差')}", 0.0), 0.0, NUM2, "有效报价：基数+税费+服务费-到手价"),
    ("全部金额勾稽差", (f"=ROUND(SUM({base_rng})+SUM({tax_rng})+SUM({fee_rng})-SUM({landed_rng}),2)", 0.0), 0.0, NUM2, "全部报价逐行加总勾稽"),
]
for i, (name, fv, exp, fmt, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, fv, fmt=fmt); put(ws, i, 3, exp, fmt=fmt); put(ws, i, 4, note)
notes = [
    "闭合要求：有效报价+剔除报价=报价总数；五类剔除原因合计=剔除报价数；四类定位合计=SKU数。",
    "金额勾稽：人民币基数+税费+服务费-统一到手价=0；按有效报价与全部报价分别复核。",
    "中位数口径：类目与SKU中位数均只使用有效报价标准单位价，矩阵底稿显式保留筛选过程。",
]
for k, n in enumerate(notes, 21):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=4)
autowidth(ws, [24, 16, 14, 64]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
formula_count = len(EXPECT)
out = os.path.join(DEL, "跨境免税竞品价格专项采集报告.xlsx")
cache_count = save_cached(wb, out)

def validate_cache_readback(path):
    wbv = openpyxl.load_workbook(path, data_only=True)
    errors, max_diff = [], 0.0
    for (sheet, coord), exp in EXPECT.items():
        got = wbv[sheet][coord].value
        if isinstance(exp, str):
            ok = (got in ("", None)) if exp == "" else (got == exp)
            if not ok: errors.append((sheet, coord, exp, got))
            continue
        if got is None:
            errors.append((sheet, coord, exp, got)); continue
        diff = abs(float(got) - float(exp)); max_diff = max(max_diff, diff)
        if diff > 1e-7: errors.append((sheet, coord, exp, got))
    assert not errors, errors[:10]
    return max_diff
cache_readback_max_error = validate_cache_readback(out)
print("formula_count=", formula_count, "cache_count=", cache_count, "semantic_err=", err, "cache_err=", cache_readback_max_error)
print("saved", out)

# ---------- stats.json ----------
def amount_json(x):
    return {k: float(v) for k, v in x.items()}
def u6(x): return f"{float(x):.6f}"
def cat_line(cat):
    st = CAT_STATS[cat]
    return f"{cat}有效{st['count']}条，中位数{u6(st['median'])}元/{CATS[cat]['unit']}，四带{st['bands'][0]}/{st['bands'][1]}/{st['bands'][2]}/{st['bands'][3]}"
def pos_line(pos):
    ids = [s[0] for s in SKUS if SKU_STATS[s[0]]["position"] == pos]
    return "、".join(ids) if ids else "无"

stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY, "report_date": REPORT_DATE.isoformat(),
    "counts": {
        "quotes": len(QUOTES), "current_quotes": len(SKUS) * len(CHANNELS), "duplicate_rows": len(DUP_SPECS),
        "valid_quotes": len(VALID), "invalid_quotes": len(INVALID), "skus": len(SKUS),
        "categories": len(CAT_ORDER), "channels": len(CHANNELS), "currencies": len(FX),
    },
    "reason_counts": {r: REASON_CNT[r] for r in REASON_ORDER},
    "position_counts": {p: POS_CNT[p] for p in POS_NAMES},
    "amounts": {"all": amount_json(AMT_ALL), "valid": amount_json(AMT_VALID)},
    "categories": {cat: {
        "count": CAT_STATS[cat]["count"], "min": float(CAT_STATS[cat]["min"]), "median": float(CAT_STATS[cat]["median"]),
        "max": float(CAT_STATS[cat]["max"]), "mean": float(CAT_STATS[cat]["mean"]),
        "bands": dict(zip(BAND_NAMES, CAT_STATS[cat]["bands"])), "dominant": CAT_STATS[cat]["dominant"],
        "spread": float(CAT_STATS[cat]["spread"]), "standard_unit": CATS[cat]["unit"],
    } for cat in CAT_ORDER},
    "skus": {s[0]: {
        "category": SKU_STATS[s[0]]["category"], "label": SKU_STATS[s[0]]["label"], "count": SKU_STATS[s[0]]["count"],
        "min": float(SKU_STATS[s[0]]["min"]), "median": float(SKU_STATS[s[0]]["median"]), "max": float(SKU_STATS[s[0]]["max"]),
        "category_median": float(SKU_STATS[s[0]]["cat_median"]), "index": float(SKU_STATS[s[0]]["index"]),
        "position": SKU_STATS[s[0]]["position"], "spread": float(SKU_STATS[s[0]]["spread"]),
        "min_channel": SKU_STATS[s[0]]["min_channel"], "max_channel": SKU_STATS[s[0]]["max_channel"],
        "advice": SKU_STATS[s[0]]["advice"],
    } for s in SKUS},
    "channels": {c[0]: CHANNEL_STATS[c[0]] for c in CHANNELS},
    "per_quote": [{
        "quote_id": q["quote_id"], "sku": q["sku"], "category": q["category"], "channel": q["channel"],
        "seller": q["seller"], "currency": q["currency"], "list_price": float(q["list_price"]),
        "shipping": float(q["shipping"]), "basis": q["basis"], "stock": q["stock"], "seq": q["seq"],
        "day": q["day"].isoformat(), "fx": float(q["fx"]), "base_rmb": float(q["base_rmb"]),
        "tax_rmb": float(q["tax_rmb"]), "service_rmb": float(q["service_rmb"]), "landed_rmb": float(q["landed_rmb"]),
        "unit_price": float(q["unit_price"]), "exclude_reason": q["exclude_reason"], "valid": q["valid"],
    } for q in QUOTES],
    "closures": {
        "valid_plus_invalid_equals_total": len(VALID) + len(INVALID) == len(QUOTES),
        "reason_sum_equals_invalid": sum(REASON_CNT.values()) == len(INVALID),
        "position_sum_equals_sku": sum(POS_CNT.values()) == len(SKUS),
        "band_sum_by_category": {cat: sum(CAT_STATS[cat]["bands"]) == CAT_STATS[cat]["count"] for cat in CAT_ORDER},
        "amount_reconciliation_all": float(AMT_ALL["diff"]), "amount_reconciliation_valid": float(AMT_VALID["diff"]),
    },
    "formulas": {"count": formula_count, "ooxml_cache_count": cache_count,
                 "semantic_max_error": err, "cache_readback_max_error": cache_readback_max_error},
    "attachments": ["附件01_跨境采集任务书与口径规则.xlsx", "附件02_竞品SKU与渠道主数据.xlsx", "附件03_跨境免税报价明细.xlsx",
                    "附件04_汇率税费与渠道参数.xlsx", "附件05_异常报价识别与价格带规则.xlsx"],
    "deliverable": "跨境免税竞品价格专项采集报告.xlsx",
}
assert stats["closures"]["amount_reconciliation_all"] == 0.0 and stats["closures"]["amount_reconciliation_valid"] == 0.0
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")

# ---------- spec.json / TASK.md / docs ----------
SKILL_DESC = "零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。"
ROLES = "定价分析专员、竞争情报专员、商品运营专员、零售定价专员、跨境电商运营、数据分析专员"
ABILITY_OPTIONS = "竞品价格采集整理 ||| 币种折算与口径统一 ||| 价格带统计与中位数计算 ||| 市场定位判定 ||| 异常数据识别剔除"
ATT_NAMES = stats["attachments"]
DEL_NAME = stats["deliverable"]
ch_count_text = "、".join(f"{c[0]}有效{CHANNEL_STATS[c[0]]['valid']}条/剔除{CHANNEL_STATS[c[0]]['excluded']}条" for c in CHANNELS)
cat_result_text = "；".join(cat_line(cat) for cat in CAT_ORDER)
pos_result_text = "；".join(f"{p}{POS_CNT[p]}个（{pos_line(p)}）" for p in POS_NAMES)
reason_text = "、".join(f"{r}{REASON_CNT[r]}条" for r in REASON_ORDER)
sku_detail_text = "；".join(
    f"{s[0]}{SKU_STATS[s[0]]['position']}（指数{u6(SKU_STATS[s[0]]['index'])}，有效{SKU_STATS[s[0]]['count']}条，中位数{u6(SKU_STATS[s[0]]['median'])}元/{CATS[s[1]]['unit']}）"
    for s in SKUS)
insight_sku = "M1"
insight = SKU_STATS[insight_sku]

prompt = f"""你是棉朵BloomBaby跨境定价分析专员。棉朵（上海）母婴科技有限公司需要对进口奶粉、进口纸尿裤、进口洗护三类跨境母婴竞品开展跨境与免税渠道竞品价格专项采集，输出《跨境免税竞品价格专项采集报告.xlsx》，供进口商品价格带比对、市场定位判定与后续定价策略输入使用。本场景只看跨境平台、免税渠道与海外直邮，不处理国内电商平台常规采集。

现提供：附件01跨境采集任务书与口径规则（折算、税费、去重、精度、统计闭合口径）；附件02竞品SKU与渠道主数据（9个SKU、5类渠道、标准单位与授权口径）；附件03跨境免税报价明细（多币种报价、运费、价格口径、库存、页面规格、采集序号与整理键）；附件04汇率税费与渠道参数（5种币种汇率、类目税率、有效单位价区间、价格带上界、渠道服务费率）；附件05异常报价识别与价格带规则（五类剔除规则、授权卖家矩阵、市场定位阈值）。

请完成：①按SKU ID、渠道、卖家类型、采集序号整理竞品报价，建立整理键并识别同键旧报价；②按商品外币价、运费外币、汇率、价格口径、类目税率与渠道服务费率，计算人民币基数、税费、服务费、统一到手价和标准单位价，金额保留2位、单位价保留6位；③仅使用有效报价，按类目统计价格带、最低值、中位数、最高值、均值和主导价格带；④计算SKU有效报价中位数、类目中位数、价格指数，按<0.90显著低价、0.90-1.10贴近主流、1.10-1.30中高端、≥1.30高端溢价判定进口市场定位；⑤按重复旧报价、规格不一致、无有效库存、非授权渠道、价格离群五个优先级识别并剔除异常报价；⑥输出渠道覆盖、计数闭合、价格带闭合、定位闭合与金额勾稽核验，所有勾稽差必须为0。报告需保留可复算公式、输入快照、清洗明细、价格带统计、SKU定位、异常清单与核验说明。"""

steps = [
    "整理竞品采集报价：用SKU ID关联主数据，按SKU ID+渠道+卖家类型建立整理键；同键报价比较采集序号，保留最高序号，旧序号进入剔除候选。",
    "统一币种与税费口径：人民币基数=ROUND((商品外币价+运费外币)×汇率,2)；未税价补提类目税费，免税价/含税价不重复补提；服务费=ROUND(人民币基数×渠道费率,2)；统一到手价=基数+税费+服务费。",
    "计算标准单位价：按SKU标准单位数把统一到手价折算为奶粉元/100g、纸尿裤元/片、洗护元/100ml，ROUND_HALF_UP保留6位。",
    "识别并剔除异常：按重复旧报价→规格不一致→无有效库存→非授权渠道→价格离群优先级判定，剔除报价不得进入价格带、中位数或市场定位。",
    "统计价格带与中位数：仅用有效报价按类目计算有效数、最低、中位数、最高、均值和四个价格带计数，逐类目验证四带合计=有效报价数。",
    "判定市场定位并闭合：计算SKU中位数、类目中位数、价格指数和定位；输出异常清单、渠道覆盖、计数闭合、金额勾稽差=0的核验证据。",
]

golden = f"""《跨境免税竞品价格专项采集报告》目标结论
（棉朵BloomBaby · 跨境与免税渠道 · 报告基准日2026-11-30）

一、总体结论
本次专项采集覆盖3个类目、9个竞品SKU、5类渠道、5种币种，共{len(QUOTES)}条报价（{len(SKUS) * len(CHANNELS)}条当前报价+{len(DUP_SPECS)}条同键旧报价）。清洗后有效报价{len(VALID)}条、剔除报价{len(INVALID)}条，计数闭合：{len(VALID)}+{len(INVALID)}={len(QUOTES)}。有效报价人民币基数合计{fmoney(AMT_VALID['base'])}元、税费{fmoney(AMT_VALID['tax'])}元、服务费{fmoney(AMT_VALID['service'])}元、统一到手价{fmoney(AMT_VALID['landed'])}元；基数+税费+服务费-到手价勾稽差0.00元。

二、采集整理与异常剔除
五类剔除原因分布：{reason_text}。重复旧报价按同一整理键保留最高采集序号；规格不一致、无有效库存、非授权渠道和价格离群均不进入有效统计。渠道覆盖闭合：{ch_count_text}。

三、币种折算与口径统一
所有CNY/HKD/USD/EUR/JPY报价统一折算为人民币到手价。未税价按类目税率补提税费，免税价不重复补提；服务费按渠道费率计提。标准单位价统一为进口奶粉元/100g、进口纸尿裤元/片、进口洗护元/100ml，金额2位、单位价6位。

四、价格带统计与中位数
{cat_result_text}。各类目四个价格带计数均闭合到该类目有效报价数。

五、进口市场定位判定
SKU定位分布：{pos_result_text}。逐项结果：{sku_detail_text}。价格指数=SKU中位数÷类目中位数，分母用MAX(类目中位数,1)保护。

六、定价策略输入
显著低价SKU（{pos_line('显著低价')}）可作为跨境引流价格观察对象；高端溢价SKU（{pos_line('高端溢价')}）应拆分品牌溢价、直邮运费和税费口径影响。以{insight_sku}为例，其有效最低渠道为{insight['min_channel']}、最高渠道为{insight['max_channel']}，SKU中位数为{u6(insight['median'])}元/{CATS[SKU_STATS[insight_sku]['category']]['unit']}，价差/中位数{u6(insight['spread'])}，说明同一进口SKU在免税渠道与直邮渠道之间存在显著到手价分层。

七、核验
交付物含8张工作表：采集结论总览、有效报价清洗核算、价格带统计、SKU市场定位判定、异常报价识别剔除、价格矩阵底稿、采集说明、统计与核验。全部{formula_count}个公式均写入OOXML缓存，缓存回读误差0；价格带、定位、剔除原因和金额勾稽全部闭合。"""

rubrics = [
    ["竞品价格采集整理完整正确", f"报价整理必须覆盖3类目×3SKU×5渠道形成的{len(SKUS) * len(CHANNELS)}条当前报价及{len(DUP_SPECS)}条同键旧报价，共{len(QUOTES)}条；整理键=SKU ID+渠道+卖家类型；同键只保留最高采集序号", "跨境采集常出现同页重复抓取和渠道重复铺货，整理键与采集序号是去重的唯一稳定锚点", "附件02采集整理规则、附件03报价明细、交付物有效报价清洗核算/采集说明", f"报价总数{len(QUOTES)}条、当前报价{len(SKUS) * len(CHANNELS)}条、旧报价{len(DUP_SPECS)}条，容差±0", "允许调整列顺序，但整理键、采集序号、SKU映射和渠道映射必须可追溯", "直接把重复报价计入统计，或只按报价ID去重——采集整理失败"],
    ["币种折算与税费口径统一正确", f"每笔报价按人民币基数、税费、服务费、统一到手价四步计算；有效报价合计基数{fmoney(AMT_VALID['base'])}元、税费{fmoney(AMT_VALID['tax'])}元、服务费{fmoney(AMT_VALID['service'])}元、到手价{fmoney(AMT_VALID['landed'])}元，勾稽差0.00元", "跨境和免税报价混杂币种、运费、税费和渠道费，任一环口径错配都会造成跨渠道价格不可比", "附件04汇率税费与渠道参数、交付物有效报价清洗核算/统计与核验", "金额容差±0.01元；汇率4位、金额2位、勾稽差=0.00元", "允许汇率参数表位置不同，但折算顺序、未税价补提和免税价不重复补提必须一致", "只换算商品价不含运费税费，或对免税价再次计税——币种税费统一失败"],
    ["价格带统计与中位数计算正确", f"三类目有效报价与中位数必须为：{cat_result_text}", "价格带统计必须只使用有效报价；中位数是进口市场价格定位的基准，受异常报价污染会直接传导到定位错误", "附件04类目税费与价格带、交付物价格带统计/价格矩阵底稿", "各类目有效数、四带计数容差±0；中位数容差±0.000001", "允许价格带命名排版差异，但左闭右开边界、四带互斥和类目中位数必须一致", "把剔除报价纳入中位数，或四带合计不等于有效报价数——价格带统计失败"],
    ["进口市场定位判定正确", f"9个SKU定位分布必须为显著低价{POS_CNT['显著低价']}、贴近主流{POS_CNT['贴近主流']}、中高端{POS_CNT['中高端']}、高端溢价{POS_CNT['高端溢价']}；逐项为：{sku_detail_text}", "市场定位必须把SKU中位数与同类目中位数统一比价，不能用原始外币价或单渠道价格直接判断", "附件05价格带与定位规则、交付物SKU市场定位判定", "价格指数容差±0.000001；定位计数容差±0", "允许定位名称同义表达，但0.90/1.10/1.30阈值与类目中位数分母不得改变", "用单渠道最低价代替SKU中位数，或未按类目分别判定——市场定位失败"],
    ["异常报价识别剔除正确", f"剔除报价{len(INVALID)}条，五类原因必须为：{reason_text}；有效报价{len(VALID)}条", "异常识别必须按优先级互斥归类，否则同一报价会被重复计数或遗漏首要原因", "附件05异常规则矩阵、交付物异常报价识别剔除/有效报价清洗核算", "五类原因计数容差±0；有效+剔除必须等于报价总数", "允许复核动作措辞不同，但五类触发规则和优先级必须一致", "只标记异常不剔除、将旧报价和最新报价同时计入、漏判价格离群——异常剔除失败"],
    ["渠道覆盖与授权核验正确", f"5类渠道全部覆盖且逐渠道闭合：{ch_count_text}；授权口径为跨境平台仅平台自营/官方旗舰、免税渠道仅免税自营、海外直邮仅海外官方直邮", "跨境与免税渠道卖家主体差异决定价格可比性，非授权报价会扭曲低价带", "附件02渠道主数据、附件05授权卖家矩阵、交付物价格带统计渠道覆盖核验", "每渠道采集数=有效数+剔除数，容差±0", "允许渠道顺序不同，但五类渠道和授权卖家口径必须完整", "只看跨境平台不看免税/直邮，或接受第三方卖家报价——渠道覆盖失败"],
    ["计数闭合与金额勾稽正确", f"全部计数与金额必须闭合：{len(VALID)}+{len(INVALID)}={len(QUOTES)}；五类剔除原因合计{len(INVALID)}；四类定位合计{len(SKUS)}；三类目价格带分别闭合；有效报价和全部报价金额勾稽差均为0.00元", "计数闭合与金额勾稽是采集结果可审计的底线，任一断链都说明统计口径或公式引用错误", "附件01统计闭合口径、交付物统计与核验", "全部计数容差±0；金额勾稽差=0.00元", "允许核验区布局不同，但每个闭合关系必须有公式或可复算路径", "分布合计不等于总数、金额差用人工调平、缺少逐项核验——闭合失败"],
    ["金额、单位价与指数精度正确", "金额Decimal+ROUND_HALF_UP保留2位；标准单位价、价格指数、价差/中位数保留6位；百分比和比率不得混用单位", "多币种折算对舍入敏感，精度不统一会产生假价差和错误定位", "附件01折算与统一口径、交付物有效报价清洗核算/SKU市场定位判定", "金额容差±0.01元；单位价与指数容差±0.000001", "允许显示千分位或百分比格式差异，但底层舍入与单位必须一致", "金额保留多位尾差、单位价不足6位、元/100g与元/片混比——精度失败"],
    ["交付物完整性与可追溯", f"交付物必须包含8张工作表：采集结论总览/有效报价清洗核算/价格带统计/SKU市场定位判定/异常报价识别剔除/价格矩阵底稿/采集说明/统计与核验；{formula_count}个公式真实存在且OOXML缓存可回读；附件不预设统计结论", "采集报告要服务定价复核，公式、输入快照、矩阵底稿和异常证据缺一不可", "附件01~05、deliverables/跨境免税竞品价格专项采集报告.xlsx", "8表齐全容差±0；公式缓存回读误差0；关键结果须由附件输入独立复算", "允许工作表命名与列序调整，但八大模块功能和证据链不得缺失", "交付物全为硬编码、缺输入快照或异常清单、附件直接给出统计结论——完整性失败"],
    ["跨境价格治理洞察与定价输入（加分项）", f"提出至少1条基于实算结果的跨境定价洞察，例如{insight_sku}有效最低渠道为{insight['min_channel']}、最高渠道为{insight['max_channel']}，median{u6(insight['median'])}元/{CATS[SKU_STATS[insight_sku]['category']]['unit']}、价差/中位数{u6(insight['spread'])}，说明免税与直邮渠道存在显著到手价分层", "加分项要求把采集统计转化为定价策略输入，而不是复述通用跨境价差异", "stats.json skus实算结果、交付物SKU市场定位判定", "洞察引用数值容差±0.000001，且必须与SKU定位结果一致", "允许选择其他SKU或渠道对，但数值必须可由附件和交付物复算", "只给无数据支撑的泛泛建议——加分项不成立"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID, "s2": "零售定价管理工作流", "s3": "采集竞争商品价格", "industry": "零售电商",
    "meta_hit": True, "skill_desc": SKILL_DESC, "roles": ROLES,
    "ability_options": ABILITY_OPTIONS, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "8年零售定价与跨境母婴竞品分析经验，主导过进口奶粉、纸尿裤、洗护品类跨境平台、免税渠道与海外直邮价格专项采集；熟悉多币种报价整理、汇率折算、税费与渠道费口径统一、标准单位价换算、价格带统计与中位数计算、进口市场定位判定、异常报价识别剔除；能够把多币种采集明细、汇率税费参数、渠道授权规则和SKU主数据转化为可审计、可复算的竞品价格采集报告。",
    "prompt": prompt,
    "attach_list": "附件01_跨境采集任务书与口径规则.xlsx；附件02_竞品SKU与渠道主数据.xlsx；附件03_跨境免税报价明细.xlsx；附件04_汇率税费与渠道参数.xlsx；附件05_异常报价识别与价格带规则.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为跨境与免税渠道竞品价格专项采集不是单表价格摘录。附件01固化折算、税费、去重、精度和闭合口径；附件02提供SKU、规格、标准单位、渠道与授权主数据；附件03提供多币种原始报价、运费、库存、页面规格、采集序号和整理键；附件04提供汇率、类目税率、有效区间、价格带边界和渠道费率；附件05提供异常剔除优先级、授权卖家矩阵与市场定位阈值。缺任一附件，报价整理、币种税费统一、价格带统计、定位判定或异常剔除均不能唯一复算。",
    "long_attach2": f"交付物含8张工作表：采集结论总览给出采集规模、有效/剔除、类目中位数、定位分布和金额勾稽；有效报价清洗核算保留逐行币种折算、税费、服务费、到手价、标准单位价和五项核验；价格带统计保留三类目有效数、中位数、均值与四带分布；SKU市场定位判定保留9个SKU中位数、类目中位数、价格指数、定位和策略输入；异常报价识别剔除输出{len(INVALID)}条异常证据；价格矩阵底稿显式支持中位数复算；采集说明保存SKU、报价、汇率、类目和渠道输入快照；统计与核验闭合计数、价格带、定位和金额勾稽。压缩会丢失复核证据链。",
    "steps": steps,
    "golden": golden,
    "deliverable": "跨境免税竞品价格专项采集报告.xlsx（deliverables/，8个工作表：采集结论总览/有效报价清洗核算/价格带统计/SKU市场定位判定/异常报价识别剔除/价格矩阵底稿/采集说明/统计与核验，真实公式含OOXML缓存）",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "定价分析专员",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written")

ability_table = ABILITY_OPTIONS.replace("|||", "\\|\\|\\|") + " [5/5]"
att_text = "、".join(ATT_NAMES)
tmp_text = "spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js"
created = "2026-12-04"

task_md = f"""---
title: 采集竞争商品价格 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {created}
updated: {created}
owner: self
source: ai
---

# 采集竞争商品价格 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 采集竞争商品价格 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_table} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby跨境与免税渠道竞品价格专项采集。采集对象为进口奶粉、进口纸尿裤、进口洗护三类跨境母婴竞品；渠道为跨境平台A、跨境平台B、免税渠道A、免税渠道B、海外直邮；币种为CNY/HKD/USD/EUR/JPY。任务链路为竞品价格采集整理→币种折算与口径统一→异常报价识别剔除→价格带统计与中位数计算→进口市场定位判定→定价策略输入。

## 与同波其他题区隔

- 本题是**跨境与免税渠道专项采集**，与T1国内电商平台常规采集场景区隔。
- 本题处理多币种、跨境税费、免税价、渠道服务费和海外直邮运费，不处理天猫/京东/抖音国内常规平台价盘。
- 核心证据是整理键去重、汇率税费统一、标准单位价、类目中位数、SKU价格指数和五类异常剔除。
- 本题只做竞争商品价格采集与统计，不发布棉朵BloomBaby自身销售价格。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约（与组一相同）；`ability_pick=[0,1,2,3,4]`，answer.json 能力串合成 `[5/5]` 后缀且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 报价：{len(QUOTES)}条={len(SKUS) * len(CHANNELS)}条当前报价+{len(DUP_SPECS)}条同键旧报价；有效{len(VALID)}条、剔除{len(INVALID)}条，计数闭合。
- 异常：{reason_text}。
- 金额：有效报价人民币基数{fmoney(AMT_VALID['base'])}元、税费{fmoney(AMT_VALID['tax'])}元、服务费{fmoney(AMT_VALID['service'])}元、统一到手价{fmoney(AMT_VALID['landed'])}元；金额勾稽差0.00元。
- 价格带：{cat_result_text}。
- 定位：{pos_result_text}。
- 渠道：{ch_count_text}。
- 交付物：8个工作表，公式{formula_count}个，OOXML缓存{cache_count}个；公式语义复算最大误差{err}，缓存回读最大误差{cache_readback_max_error}。

## 产物清单

- `attachments/`（5）：{att_text}
- `deliverables/`（1）：{DEL_NAME}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：{tmp_text}
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(task_md)

doc_md = f"""---
title: 采集竞争商品价格 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {created}
updated: {created}
owner: self
source: ai
---

# 采集竞争商品价格

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 采集竞争商品价格 |
| 场景 | 跨境与免税渠道竞品价格专项采集：多币种报价、汇率税费统一、价格带与median、进口市场定位、异常报价剔除 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：竞品价格采集整理、币种折算与口径统一、价格带统计与中位数计算、市场定位判定、异常数据识别剔除。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 采集对象：进口奶粉、进口纸尿裤、进口洗护三类跨境母婴竞品，每类3个竞品SKU，共9个SKU。
- 渠道：跨境平台A、跨境平台B、免税渠道A、免税渠道B、海外直邮；与国内电商平台常规采集区隔。
- 币种：CNY/HKD/USD/EUR/JPY，统一折算人民币到手价。
- 统一口径：人民币基数=(商品外币价+运费外币)×汇率；未税价补提类目税费；免税价/含税价不重复补提；服务费按渠道费率计提。
- 标准单位：奶粉元/100g、纸尿裤元/片、洗护元/100ml。
- 异常剔除优先级：重复旧报价→规格不一致→无有效库存→非授权渠道→价格离群。
- 市场定位：价格指数=SKU中位数÷类目中位数；<0.90显著低价、0.90-1.10贴近主流、1.10-1.30中高端、≥1.30高端溢价。

## 与同波题目的实质区隔

本题是“采集竞争商品价格”P1题（组二meta），场景为**跨境与免税渠道竞品价格专项采集**。T1为国内电商平台常规采集，面向天猫/京东/抖音母婴竞品价格整理；本题面向跨境平台、免税渠道与海外直邮，必须处理多币种汇率、进口税费、免税价、渠道服务费、海外直邮运费和授权卖家口径。两题不共享价格口径，不能用国内平台人民币标价直接替代本题到手价。

## 关键数字（stats.json实算）

- 报价：总{len(QUOTES)}条、有效{len(VALID)}条、剔除{len(INVALID)}条；闭合差0。
- 异常：{reason_text}。
- 金额：有效到手价{fmoney(AMT_VALID['landed'])}元；有效金额勾稽差{stats['closures']['amount_reconciliation_valid']:.2f}元，全部金额勾稽差{stats['closures']['amount_reconciliation_all']:.2f}元。
- 价格带：{cat_result_text}。
- 定位：{pos_result_text}。
- 渠道：{ch_count_text}。
- 公式：{formula_count}个；OOXML缓存：{cache_count}个；缓存回读误差{cache_readback_max_error}；公式语义独立复算最大误差{err}。

## 产物清单

- attachments/：{att_text}
- deliverables/：{DEL_NAME}（8表）
- tmp/：{tmp_text}
"""
docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
with open(os.path.join(docs_dir, f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(doc_md)
print("TASK.md and docs/tasks written")
