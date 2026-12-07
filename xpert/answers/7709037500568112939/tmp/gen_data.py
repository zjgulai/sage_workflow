#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037500568112939 商家清退结算批次待结款项与现金净额清算。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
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

TID = "7709037500568112939"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
CUTOFF, PAY_DATE = date(2026, 11, 30), date(2026, 12, 5)
BATCH_ID = "CLR-2026-11-B07"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def fnum(x): return float(x)

RATES = {
    "母婴用品": D("0.050"),
    "喂养用品": D("0.048"),
    "洗护用品": D("0.060"),
    "玩具": D("0.055"),
}
PAY_RATE = D("0.006")
CATEGORY_ORDER = ["A", "B", "D", "E", "U"]
CATEGORY_DESC = {
    "A": "已完成且无未决售后，计入本期应付",
    "B": "在途或账期未到，本期剔除并转下期",
    "D": "已取消或未收款，本期剔除",
    "E": "已完成但存在退款冲回，净额计入后冲回",
    "U": "风控或争议冻结，本期剔除",
}
SHOP_ROWS = [
    ("SH-01", "清退店铺01", "20000.00"),
    ("SH-02", "清退店铺02", "15000.00"),
    ("SH-03", "清退店铺03", "12000.00"),
    ("SH-04", "清退店铺04", "8000.00"),
    ("SH-05", "清退店铺05", "10000.00"),
]
# order, shop, category, class, gross, shipping cost, platform subsidy, adjustment
ORDER_ROWS = [
    ("O-001","SH-01","母婴用品","A","1280.00","18.00","30.00","0.00"),
    ("O-002","SH-01","喂养用品","A","860.50","12.00","15.00","0.00"),
    ("O-003","SH-01","洗护用品","E","542.80","10.00","0.00","-5.00"),
    ("O-004","SH-01","母婴用品","A","1145.20","16.00","25.00","0.00"),
    ("O-005","SH-01","玩具","B","699.90","14.00","0.00","0.00"),
    ("O-006","SH-01","母婴用品","D","780.00","0.00","0.00","0.00"),
    ("O-007","SH-01","喂养用品","A","932.40","13.00","10.00","0.00"),
    ("O-008","SH-01","母婴用品","E","1024.60","15.00","20.00","-8.00"),
    ("O-009","SH-01","洗护用品","A","468.30","9.00","0.00","6.00"),
    ("O-010","SH-02","喂养用品","A","1188.00","16.00","20.00","0.00"),
    ("O-011","SH-02","母婴用品","U","1320.00","18.00","0.00","0.00"),
    ("O-012","SH-02","洗护用品","E","725.60","11.00","0.00","-10.00"),
    ("O-013","SH-02","母婴用品","A","995.40","15.00","15.00","0.00"),
    ("O-014","SH-02","玩具","B","588.80","12.00","0.00","0.00"),
    ("O-015","SH-02","喂养用品","D","640.00","0.00","0.00","0.00"),
    ("O-016","SH-02","母婴用品","E","1068.70","16.00","18.00","-12.00"),
    ("O-017","SH-02","洗护用品","A","398.20","8.00","0.00","4.00"),
    ("O-018","SH-03","母婴用品","A","1512.30","20.00","35.00","0.00"),
    ("O-019","SH-03","喂养用品","B","842.10","12.00","0.00","0.00"),
    ("O-020","SH-03","玩具","A","765.50","13.00","10.00","0.00"),
    ("O-021","SH-03","洗护用品","D","520.00","0.00","0.00","0.00"),
    ("O-022","SH-03","母婴用品","U","998.00","14.00","0.00","0.00"),
    ("O-023","SH-03","喂养用品","E","693.60","10.00","12.00","-6.00"),
    ("O-024","SH-03","洗护用品","A","455.80","9.00","0.00","5.00"),
    ("O-025","SH-03","母婴用品","B","1210.40","17.00","0.00","0.00"),
    ("O-026","SH-04","玩具","A","688.90","12.00","8.00","0.00"),
    ("O-027","SH-04","洗护用品","U","612.40","10.00","0.00","0.00"),
    ("O-028","SH-04","母婴用品","B","934.70","14.00","0.00","0.00"),
    ("O-029","SH-04","喂养用品","D","705.00","0.00","0.00","0.00"),
    ("O-030","SH-04","母婴用品","E","812.50","13.00","15.00","-7.00"),
    ("O-031","SH-04","玩具","U","540.20","9.00","0.00","0.00"),
    ("O-032","SH-04","洗护用品","A","386.70","8.00","0.00","3.00"),
    ("O-033","SH-04","喂养用品","B","774.30","11.00","0.00","0.00"),
    ("O-034","SH-05","母婴用品","A","1365.90","19.00","30.00","0.00"),
    ("O-035","SH-05","玩具","D","498.00","0.00","0.00","0.00"),
    ("O-036","SH-05","喂养用品","A","902.60","13.00","18.00","0.00"),
    ("O-037","SH-05","洗护用品","B","536.40","9.00","0.00","0.00"),
    ("O-038","SH-05","母婴用品","U","1098.80","15.00","0.00","0.00"),
    ("O-039","SH-05","玩具","E","720.70","12.00","10.00","-5.00"),
    ("O-040","SH-05","洗护用品","A","412.50","8.00","0.00","4.00"),
]
# refund, shop, order or history id, source type, request date, status, goods refund, freight refund, reason
REFUND_ROWS = [
    ("R-001","SH-01","O-003","本批订单","2026-11-10","已确认","180.00","10.00","商品质量问题"),
    ("R-002","SH-01","O-008","本批订单","2026-11-12","已确认","260.00","15.00","破损补发失败"),
    ("R-003","SH-01","H-9001","历史已结算","2026-11-08","已确认","210.00","0.00","历史订单少件"),
    ("R-004","SH-01","H-9002","历史已结算","2026-11-18","审核中","150.00","0.00","历史物流争议"),
    ("R-005","SH-02","O-012","本批订单","2026-11-09","已确认","320.00","11.00","洗护商品破损"),
    ("R-006","SH-02","O-016","本批订单","2026-11-15","已确认","410.00","16.00","错发漏发"),
    ("R-007","SH-02","H-9101","历史已结算","2026-11-06","已确认","185.00","0.00","历史订单退差"),
    ("R-008","SH-02","H-9102","历史已结算","2026-11-20","审核中","300.00","0.00","历史退货争议"),
    ("R-009","SH-03","O-023","本批订单","2026-11-11","已确认","150.00","10.00","包装破损"),
    ("R-010","SH-03","H-9201","历史已结算","2026-11-07","已确认","220.00","0.00","历史订单少件"),
    ("R-011","SH-03","O-018","本批订单","2026-11-14","已驳回","100.00","0.00","无理由退货申诉驳回"),
    ("R-012","SH-04","O-030","本批订单","2026-11-13","已确认","205.00","13.00","商品破损"),
    ("R-013","SH-04","H-9301","历史已结算","2026-12-01","已确认","136.00","8.00","截止后确认"),
    ("R-014","SH-05","O-039","本批订单","2026-11-16","已确认","235.00","12.00","玩具配件缺失"),
    ("R-015","SH-05","H-9401","历史已结算","2026-11-05","已确认","168.00","0.00","历史订单错发"),
    ("R-016","SH-05","H-9402","历史已结算","2026-11-21","审核中","230.00","0.00","历史退款复核"),
]
DEDUCTION_ROWS = [
    ("DED-001","SH-01","消费者赔付","2800.00","清退前集中投诉赔付"),
    ("DED-002","SH-01","违规违约金","1500.00","延迟发货违约"),
    ("DED-003","SH-01","未付服务费","500.00","2026年10月服务费"),
    ("DED-004","SH-02","消费者赔付","11000.00","批量质量投诉赔付"),
    ("DED-005","SH-02","违规违约金","6200.00","售假风险处置违约"),
    ("DED-006","SH-02","未付服务费","1250.00","2026年9至10月服务费"),
    ("DED-007","SH-03","消费者赔付","1800.00","少件错发赔付"),
    ("DED-008","SH-03","违规违约金","500.00","售后超时违约"),
    ("DED-009","SH-03","未付服务费","300.00","2026年10月服务费"),
    ("DED-010","SH-04","消费者赔付","5200.00","破损投诉赔付"),
    ("DED-011","SH-04","违规违约金","3500.00","虚假宣传处置违约"),
    ("DED-012","SH-04","未付服务费","500.00","2026年10月服务费"),
    ("DED-013","SH-05","消费者赔付","800.00","配件缺失赔付"),
    ("DED-014","SH-05","违规违约金","400.00","售后超时违约"),
    ("DED-015","SH-05","未付服务费","300.00","2026年10月服务费"),
]
SHOP_NAMES = {sid: name for sid, name, dep in SHOP_ROWS}
DEPOSITS = {sid: money(dep) for sid, name, dep in SHOP_ROWS}
DEDUCTIONS = defaultdict(lambda: D("0.00"))
for did, sid, typ, amt, note in DEDUCTION_ROWS:
    DEDUCTIONS[sid] += money(amt)

ORDERS = []
for idx, (oid, sid, cat, cls, gross, ship, subsidy, adj) in enumerate(ORDER_ROWS, 1):
    order_date = date(2026, 10, 1) + timedelta(days=(idx * 7) % 45)
    finish_date = order_date + timedelta(days=8 if cls in ("A", "E") else 15)
    gross_d, ship_d, sub_d, adj_d = money(gross), money(ship), money(subsidy), money(adj)
    commission = money(gross_d * RATES[cat])
    payment = money(gross_d * PAY_RATE)
    net = money(gross_d - commission - payment - ship_d + sub_d + adj_d)
    ORDERS.append(dict(
        id=oid, shop=sid, shop_name=SHOP_NAMES[sid], category=cat, cls=cls,
        order_date=order_date, finish_date=finish_date, gross=gross_d,
        commission_rate=RATES[cat], commission=commission, payment_rate=PAY_RATE,
        payment=payment, shipping=ship_d, subsidy=sub_d, adjustment=adj_d, net=net,
        payable=(cls in ("A", "E")), payable_net=net if cls in ("A", "E") else D("0.00"),
        reason=CATEGORY_DESC[cls]
    ))
ORDER_BY_ID = {o["id"]: o for o in ORDERS}
REFUNDS = []
for rid, sid, oid, src, req, status, goods, freight, reason in REFUND_ROWS:
    reqd = dt(req)
    total = money(D(goods) + D(freight))
    recognized = status == "已确认" and reqd <= CUTOFF
    REFUNDS.append(dict(
        id=rid, shop=sid, order=oid, source=src, request_date=reqd, status=status,
        goods=money(goods), freight=money(freight), total=total,
        recognized=recognized, recognized_amount=total if recognized else D("0.00"), reason=reason,
        current_order=oid in ORDER_BY_ID
    ))
for o in ORDERS:
    o["refund"] = sum((r["recognized_amount"] for r in REFUNDS if r["order"] == o["id"] and r["recognized"]), D("0.00"))
    o["contribution"] = money(o["payable_net"] - o["refund"])

MERCHANTS = {}
for sid, name, dep in SHOP_ROWS:
    deposit = DEPOSITS[sid]
    deduction = money(DEDUCTIONS[sid])
    used = min(deposit, deduction)
    returned = money(deposit - used)
    shortfall = money(max(deduction - used, D("0.00")))
    order_payable = sum((o["payable_net"] for o in ORDERS if o["shop"] == sid), D("0.00"))
    refund_amt = sum((r["recognized_amount"] for r in REFUNDS if r["shop"] == sid), D("0.00"))
    order_cash = money(order_payable - refund_amt)
    cash_net = money(order_cash + returned - shortfall)
    MERCHANTS[sid] = dict(
        shop=sid, name=name, deposit=deposit, deduction=deduction, used=used,
        returned=returned, shortfall=shortfall, order_payable=order_payable,
        refund=refund_amt, order_cash=order_cash, cash_net=cash_net,
        conclusion="付款" if cash_net >= 0 else "追款",
        eligible_count=sum(1 for o in ORDERS if o["shop"] == sid and o["payable"]),
        e_count=sum(1 for o in ORDERS if o["shop"] == sid and o["cls"] == "E")
    )

CAT_CNT = Counter(o["cls"] for o in ORDERS)
CAT_STATS = {}
for cls in CATEGORY_ORDER:
    rows = [o for o in ORDERS if o["cls"] == cls]
    CAT_STATS[cls] = dict(
        count=len(rows), gross=sum((o["gross"] for o in rows), D("0.00")),
        commission=sum((o["commission"] for o in rows), D("0.00")),
        payment=sum((o["payment"] for o in rows), D("0.00")),
        shipping=sum((o["shipping"] for o in rows), D("0.00")),
        subsidy=sum((o["subsidy"] for o in rows), D("0.00")),
        adjustment=sum((o["adjustment"] for o in rows), D("0.00")),
        net=sum((o["net"] for o in rows), D("0.00")),
        payable_net=sum((o["payable_net"] for o in rows), D("0.00")),
        refund=sum((o["refund"] for o in rows), D("0.00")),
        contribution=sum((o["contribution"] for o in rows), D("0.00")),
    )
ORDER_TOTALS = dict(
    gross=sum((o["gross"] for o in ORDERS), D("0.00")),
    commission=sum((o["commission"] for o in ORDERS), D("0.00")),
    payment=sum((o["payment"] for o in ORDERS), D("0.00")),
    shipping=sum((o["shipping"] for o in ORDERS), D("0.00")),
    subsidy=sum((o["subsidy"] for o in ORDERS), D("0.00")),
    adjustment=sum((o["adjustment"] for o in ORDERS), D("0.00")),
    net=sum((o["net"] for o in ORDERS), D("0.00")),
    payable_net=sum((o["payable_net"] for o in ORDERS), D("0.00")),
    refund=sum((o["refund"] for o in ORDERS), D("0.00")),
    contribution=sum((o["contribution"] for o in ORDERS), D("0.00")),
)
RECOGNIZED_REFUNDS = [r for r in REFUNDS if r["recognized"]]
REFUND_TOTAL = sum((r["recognized_amount"] for r in RECOGNIZED_REFUNDS), D("0.00"))
CURRENT_REFUND_TOTAL = sum((r["recognized_amount"] for r in RECOGNIZED_REFUNDS if r["current_order"]), D("0.00"))
HISTORY_REFUND_TOTAL = money(REFUND_TOTAL - CURRENT_REFUND_TOTAL)
DEPOSIT_TOTAL = sum((m["deposit"] for m in MERCHANTS.values()), D("0.00"))
DEDUCTION_TOTAL = sum((m["deduction"] for m in MERCHANTS.values()), D("0.00"))
DEPOSIT_USED_TOTAL = sum((m["used"] for m in MERCHANTS.values()), D("0.00"))
DEPOSIT_RETURN_TOTAL = sum((m["returned"] for m in MERCHANTS.values()), D("0.00"))
SHORTFALL_TOTAL = sum((m["shortfall"] for m in MERCHANTS.values()), D("0.00"))
ORDER_PAYABLE_TOTAL = sum((m["order_payable"] for m in MERCHANTS.values()), D("0.00"))
CASH_NET_TOTAL = sum((m["cash_net"] for m in MERCHANTS.values()), D("0.00"))
ORDER_CASH_TOTAL = money(ORDER_PAYABLE_TOTAL - REFUND_TOTAL)
ELIGIBLE_COUNT = sum(1 for o in ORDERS if o["payable"])
EXCLUDED_COUNT = len(ORDERS) - ELIGIBLE_COUNT
PAY_SHOP_COUNT = sum(1 for m in MERCHANTS.values() if m["conclusion"] == "付款")
REC_SHOP_COUNT = sum(1 for m in MERCHANTS.values() if m["conclusion"] == "追款")
assert len(ORDERS) == 40 and len(REFUNDS) == 16 and len(MERCHANTS) == 5
assert CAT_CNT == {"A": 16, "B": 7, "D": 5, "E": 7, "U": 5}, CAT_CNT
assert len(RECOGNIZED_REFUNDS) == 11
assert ORDER_PAYABLE_TOTAL == ORDER_TOTALS["payable_net"]
assert money(ORDER_PAYABLE_TOTAL - REFUND_TOTAL + DEPOSIT_RETURN_TOTAL - SHORTFALL_TOTAL) == CASH_NET_TOTAL

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78"); HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78"); NF = Font(italic=True, size=9, color="595959")
CACHE = {}; EXPECT = {}; NUM2 = '0.00'; PCT6 = '0.000000%'; INT = '#,##0'
def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]; key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]; EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c
def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1); ws.freeze_panes = "A4"
    return ws
def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z: files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"]); rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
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
def xsumifs(sumrng, *args):
    sums = flatten(sumrng); ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum((s for i, s in enumerate(sums) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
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
        if isinstance(raw, date): return float(to_excel(raw))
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
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif,
           'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup}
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
sheet_table(wb, "结算任务书", f"{ENTITY} · 清退结算批次任务书", ["项目", "内容"], [
    ["结算主体", f"{COMPANY}（品牌：{ENTITY}）"], ["清算批次", BATCH_ID], ["冻结时点", "2026-11-30 18:00"],
    ["计划付款日", "2026-12-05"], ["对象", "5家清退店铺、40笔订单、16笔退款流水、15笔扣款"],
    ["交付物", "清退结算批次待结款项与现金净额清算报告.xlsx"], ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [26, 112])
sheet_table(wb, "分类规则", f"{ENTITY} · A/B/D/E/U分类规则", ["分类", "规则", "本期处理"], [
    [cls, CATEGORY_DESC[cls], "计入" if cls in ("A", "E") else "剔除"] for cls in CATEGORY_ORDER
], [12, 72, 30], notes=["A/E进入订单应付净额；B/D/U只统计披露，不进入本期现金清算。"])
sheet_table(wb, "清算口径", f"{ENTITY} · 待结款项清算口径", ["步骤", "口径", "勾稽要求"], [
    ["订单净额", "订单金额-佣金-支付手续费-物流补贴成本+平台补贴收入+调整金额", "逐笔2位小数"],
    ["退款冲回", "截止前已确认退款计入；审核中、已驳回、截止后确认不计入", "本批订单与历史已结算分别披露"],
    ["保证金", "扣款优先由保证金抵扣；余额返还；不足部分从未结现金扣减", "抵扣+返还=保证金余额"],
    ["现金净额", "订单应付净额-退款冲回+保证金返还-未覆盖扣款", "逐店与批次合计勾稽差为0"],
], [18, 76, 52])
wb.save(os.path.join(ATT, "附件01_清退结算任务书与分类规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "订单流水", f"{ENTITY} · 40笔清退订单流水", ["订单号", "店铺", "店铺名称", "商品类目", "订单分类", "下单日", "完结/截止日", "订单金额", "物流补贴成本", "平台补贴收入", "调整金额", "分类证据"],
    [[o["id"], o["shop"], o["shop_name"], o["category"], o["cls"], o["order_date"], o["finish_date"], float(o["gross"]), float(o["shipping"]), float(o["subsidy"]), float(o["adjustment"]), o["reason"]] for o in ORDERS],
    [14, 12, 16, 14, 12, 14, 14, 14, 14, 14, 12, 48], {6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2})
sheet_table(wb, "字段口径", f"{ENTITY} · 订单字段口径", ["字段", "说明"], [
    ["订单金额", "消费者实付口径，未扣平台费用"], ["物流补贴成本", "平台代付后向商家收回的物流补贴成本"],
    ["平台补贴收入", "平台承担并补给商家的促销补贴"], ["调整金额", "经审批的手工调整，正数增加应付，负数减少应付"],
    ["订单分类", "A/B/D/E/U按附件01规则执行"], ["历史已结算订单", "不在本表，退款冲回在附件03单列"],
], [24, 100])
wb.save(os.path.join(ATT, "附件02_清退订单流水明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "退款明细", f"{ENTITY} · 16笔退款与售后冲回流水", ["退款ID", "店铺", "关联订单", "来源类型", "申请日期", "状态", "商品退款", "运费退款", "退款原因"],
    [[r["id"], r["shop"], r["order"], r["source"], r["request_date"], r["status"], float(r["goods"]), float(r["freight"]), r["reason"]] for r in REFUNDS],
    [12, 12, 14, 16, 14, 12, 14, 14, 38], {5: "yyyy-mm-dd", 7: NUM2, 8: NUM2},
    ["只有状态=已确认且申请日期不晚于2026-11-30的流水进入本期冲回。"])
sheet_table(wb, "冲回口径", f"{ENTITY} · 退款冲回识别口径", ["项目", "口径"], [
    ["本批订单", "关联订单在附件02中；冲回同时影响订单贡献与店铺现金"], ["历史已结算", "关联订单不在附件02中；不影响订单净额，只影响店铺现金"],
    ["审核中", "未确认，不进入本期现金净额"], ["已驳回", "不构成退款负债"], ["截止后确认", "超过冻结时点，转入下期"],
], [24, 100])
wb.save(os.path.join(ATT, "附件03_退款售后冲回台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "保证金台账", f"{ENTITY} · 5家店铺保证金余额", ["店铺", "店铺名称", "保证金余额"],
    [[sid, name, float(DEPOSITS[sid])] for sid, name, dep in SHOP_ROWS], [14, 18, 18], {3: NUM2})
sheet_table(wb, "扣款明细", f"{ENTITY} · 15笔保证金扣款明细", ["扣款ID", "店铺", "扣款类型", "金额", "说明"],
    [[did, sid, typ, float(money(amt)), note] for did, sid, typ, amt, note in DEDUCTION_ROWS], [14, 12, 18, 14, 52], {4: NUM2})
sheet_table(wb, "处置规则", f"{ENTITY} · 保证金抵扣返还规则", ["规则", "执行口径"], [
    ["抵扣顺序", "消费者赔付、违规违约金、未付服务费均先由保证金抵扣"], ["返还", "保证金余额-保证金抵扣，非负"],
    ["不足", "扣款超过保证金的部分为未覆盖扣款，从现金净额扣减"], ["禁止重复", "同一扣款不得同时从保证金和订单应付重复扣减"],
], [20, 100])
wb.save(os.path.join(ATT, "附件04_保证金与扣款台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "费率参数", f"{ENTITY} · 订单费率参数", ["商品类目", "佣金费率", "支付费率", "说明"],
    [[cat, float(rate), float(PAY_RATE), "佣金与支付手续费均按订单金额分别ROUND至2位"] for cat, rate in RATES.items()],
    [18, 14, 14, 72], {2: "0.000%", 3: "0.000%"})
sheet_table(wb, "统计口径", f"{ENTITY} · 统计与勾稽口径", ["项目", "口径", "闭合要求"], [
    ["订单分类", "A/B/D/E/U五类互斥且全覆盖", "分类计数合计=40"],
    ["计入范围", "仅A/E计入本期订单应付", "计入笔数+剔除笔数=订单总数"],
    ["退款", "截止前已确认", "本批冲回+历史冲回=确认退款合计"],
    ["保证金", "抵扣+返还=余额", "逐店与批次合计同时闭合"],
    ["现金净额", "订单应付-退款+返还-未覆盖扣款", "左侧桥接=逐店现金净额合计"],
    ["百分比", "数量占比分母为40", "格式0.000000%"],
], [22, 64, 64])
sheet_table(wb, "清算检查清单", f"{ENTITY} · 清算检查清单", ["检查项", "通过标准"], [
    ["净额复算", "40笔逐笔净额与明细一致"], ["分类复算", "五类互斥且合计等于订单总数"], ["退款复算", "状态与截止日双条件"],
    ["保证金复算", "逐店抵扣、返还、未覆盖扣款准确"], ["现金桥接", "批次勾稽差为0"], ["公式缓存", "OOXML缓存回读零误差"],
], [28, 90])
wb.save(os.path.join(ATT, "附件05_结算参数与勾稽口径.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "清算结论总览"
ws.cell(1, 1, f"{ENTITY} · 清退结算批次待结款项与现金净额清算报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "冻结日", CUTOFF, "yyyy-mm-dd"), (4, "清算批次", BATCH_ID, None), (5, "计划付款日", PAY_DATE, "yyyy-mm-dd"),
    (6, "店铺数", ("=COUNTA('保证金抵扣返还'!A4:A8)", len(MERCHANTS)), INT),
]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "清算结果", "依据"], 1): put(ws, 8, j, h, bold=True, fill=HDR)
overview = [
    ["订单总数", ("=COUNTA('订单净额逐笔'!A4:A43)", len(ORDERS)), "40笔全量扫描"],
    ["计入应付订单数", ("=COUNTIF('订单净额逐笔'!N4:N43,\"计入\")", ELIGIBLE_COUNT), "仅A/E计入"],
    ["剔除订单数", ("=COUNTIF('订单净额逐笔'!N4:N43,\"剔除\")", EXCLUDED_COUNT), "B/D/U转下期或剔除"],
    ["订单应付净额", ("='保证金抵扣返还'!H9", float(ORDER_PAYABLE_TOTAL)), "A/E净额合计"],
    ["确认退款笔数", ("=COUNTIF('退款冲回明细'!J4:J19,\"是\")", len(RECOGNIZED_REFUNDS)), "状态与截止日双条件"],
    ["退款冲回合计", ("='保证金抵扣返还'!I9", float(REFUND_TOTAL)), "本批订单与历史已结算"],
    ["保证金返还合计", ("='保证金抵扣返还'!F9", float(DEPOSIT_RETURN_TOTAL)), "扣款后余额"],
    ["未覆盖扣款合计", ("='保证金抵扣返还'!G9", float(SHORTFALL_TOTAL)), "保证金不足部分"],
    ["现金净额合计", ("='保证金抵扣返还'!K9", float(CASH_NET_TOTAL)), "正数为应付商家"],
    ["清算结论", "4家付款、1家追款；SH-02现金净额-301.01", "追款店铺冻结付款并发起差额追回"],
]
for i, row in enumerate(overview, 9):
    for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(NUM2 if j == 2 and i in (12, 14, 15, 16, 17) else INT if j == 2 and i in (9, 10, 11, 13) else None))
autowidth(ws, [24, 30, 62]); wrap_all(ws, 1)

# order detail
ws = wb.create_sheet("订单净额逐笔")
headers = ["订单号", "店铺", "商品类目", "订单分类", "订单金额", "佣金费率", "佣金金额", "支付费率", "支付手续费", "物流补贴成本", "平台补贴收入", "调整金额", "订单净额", "本期处理", "计入应付净额", "确认退款冲回", "退款后净贡献", "执行动作"]
ws.cell(1, 1, f"{ENTITY} · 40笔订单净额逐笔计算").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
RATE_RANGE = "'清算说明'!$A$40:$C$43"
for row, o in enumerate(ORDERS, 4):
    base = [o["id"], o["shop"], o["category"], o["cls"], float(o["gross"])]
    for j, v in enumerate(base, 1): put(ws, row, j, v, fmt=NUM2 if j == 5 else None)
    forms = [
        (6, f'=VLOOKUP(C{row},{RATE_RANGE},2,FALSE)', float(o["commission_rate"])),
        (7, f'=ROUND(E{row}*F{row},2)', float(o["commission"])),
        (8, f'=VLOOKUP(C{row},{RATE_RANGE},3,FALSE)', float(o["payment_rate"])),
        (9, f'=ROUND(E{row}*H{row},2)', float(o["payment"])),
    ]
    for col, f, v in forms: put(ws, row, col, (f, v), fmt="0.000%" if col in (6, 8) else NUM2)
    for col, val in [(10, o["shipping"]), (11, o["subsidy"]), (12, o["adjustment"])]:
        put(ws, row, col, float(val), fmt=NUM2)
    forms2 = [
        (13, f'=ROUND(E{row}-G{row}-I{row}-J{row}+K{row}+L{row},2)', float(o["net"])),
        (14, f'=IF(OR(D{row}="A",D{row}="E"),"计入","剔除")', "计入" if o["payable"] else "剔除"),
        (15, f'=IF(N{row}="计入",M{row},0)', float(o["payable_net"])),
        (16, f'=SUMIFS(\'退款冲回明细\'!$K$4:$K$19,\'退款冲回明细\'!$C$4:$C$19,A{row})', float(o["refund"])),
        (17, f'=ROUND(O{row}-P{row},2)', float(o["contribution"])),
        (18, f'=IF(D{row}="A","本期结算",IF(D{row}="E","结算并冲回退款",IF(D{row}="B","转下期",IF(D{row}="D","取消剔除","冻结待审"))))',
         {"A": "本期结算", "E": "结算并冲回退款", "B": "转下期", "D": "取消剔除", "U": "冻结待审"}[o["cls"]]),
    ]
    for col, f, v in forms2: put(ws, row, col, (f, v), fmt=NUM2 if col in (13, 15, 16, 17) else None)
autowidth(ws, [14, 12, 14, 12, 14, 12, 14, 12, 14, 14, 14, 12, 14, 12, 14, 14, 14, 18]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# classification summary
ws = wb.create_sheet("分类汇总")
ch = ["分类", "订单数", "订单金额", "订单净额", "计入应付净额", "本批退款冲回", "退款后净贡献", "数量占比", "处理口径"]
ws.cell(1, 1, f"{ENTITY} · A/B/D/E/U分类汇总").font = TF; ws.merge_cells("A1:I1")
for j, h in enumerate(ch, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, cls in enumerate(CATEGORY_ORDER, 4):
    s = CAT_STATS[cls]
    vals = [
        cls,
        (f'=COUNTIF(\'订单净额逐笔\'!$D$4:$D$43,A{row})', s["count"]),
        (f'=SUMIF(\'订单净额逐笔\'!$D$4:$D$43,A{row},\'订单净额逐笔\'!$E$4:$E$43)', float(s["gross"])),
        (f'=SUMIF(\'订单净额逐笔\'!$D$4:$D$43,A{row},\'订单净额逐笔\'!$M$4:$M$43)', float(s["net"])),
        (f'=SUMIF(\'订单净额逐笔\'!$D$4:$D$43,A{row},\'订单净额逐笔\'!$O$4:$O$43)', float(s["payable_net"])),
        (f'=SUMIF(\'订单净额逐笔\'!$D$4:$D$43,A{row},\'订单净额逐笔\'!$P$4:$P$43)', float(s["refund"])),
        (f'=SUMIF(\'订单净额逐笔\'!$D$4:$D$43,A{row},\'订单净额逐笔\'!$Q$4:$Q$43)', float(s["contribution"])),
        (f'=B{row}/40', s["count"] / len(ORDERS)),
        CATEGORY_DESC[cls],
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 8 else NUM2 if j in (3, 4, 5, 6, 7) else INT if j == 2 else None)
put(ws, 9, 1, "合计", bold=True)
for col, val in [(2, len(ORDERS)), (3, float(ORDER_TOTALS["gross"])), (4, float(ORDER_TOTALS["net"])), (5, float(ORDER_TOTALS["payable_net"])), (6, float(CURRENT_REFUND_TOTAL)), (7, float(ORDER_TOTALS["contribution"])), (8, 1.0)]:
    L = get_column_letter(col); put(ws, 9, col, (f'=SUM({L}4:{L}8)', val), fmt=PCT6 if col == 8 else NUM2 if col >= 3 else INT, bold=True)
put(ws, 11, 1, "本批订单退款冲回", bold=True); put(ws, 11, 2, ("=F9", float(CURRENT_REFUND_TOTAL)), fmt=NUM2)
put(ws, 12, 1, "历史已结算退款冲回", bold=True); put(ws, 12, 2, ("='退款冲回明细'!K20-B11", float(HISTORY_REFUND_TOTAL)), fmt=NUM2)
put(ws, 13, 1, "确认退款冲回合计", bold=True); put(ws, 13, 2, ("=B11+B12", float(REFUND_TOTAL)), fmt=NUM2)
cat_pct_values = [D(CAT_STATS[c]["count"]) / D(len(ORDERS)) for c in CATEGORY_ORDER]
cat_pct_mean = sum(cat_pct_values, D(0)) / D(len(cat_pct_values))
cat_pct_stdev = float((sum(((p - cat_pct_mean) ** 2 for p in cat_pct_values), D(0)) / D(len(cat_pct_values) - 1)).sqrt())
put(ws, 15, 1, "分类占比样本标准差", bold=True); put(ws, 15, 2, ("=_xlfn.STDEV.S(H4:H8)", cat_pct_stdev), fmt=PCT6)
autowidth(ws, [12, 12, 16, 16, 16, 16, 16, 16, 58]); wrap_all(ws, 1)

# refund detail
ws = wb.create_sheet("退款冲回明细")
rh = ["退款ID", "店铺", "关联订单", "来源类型", "申请日期", "状态", "商品退款", "运费退款", "退款金额", "计入本期", "本期冲回金额", "退款原因"]
ws.cell(1, 1, f"{ENTITY} · 退款冲回识别").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rh))
for j, h in enumerate(rh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, r in enumerate(REFUNDS, 4):
    vals = [r["id"], r["shop"], r["order"], r["source"], r["request_date"], r["status"], float(r["goods"]), float(r["freight"])]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 5 else NUM2 if j in (7, 8) else None)
    forms = [
        (9, f'=ROUND(G{row}+H{row},2)', float(r["total"])),
        (10, f'=IF(AND(F{row}="已确认",E{row}<=\'清算结论总览\'!$B$3),"是","否")', "是" if r["recognized"] else "否"),
        (11, f'=IF(J{row}="是",I{row},0)', float(r["recognized_amount"])),
    ]
    for col, f, v in forms: put(ws, row, col, (f, v), fmt=NUM2 if col in (9, 11) else None)
    put(ws, row, 12, r["reason"])
put(ws, 20, 1, "合计", bold=True)
for col, val in [(7, float(sum((r["goods"] for r in REFUNDS), D(0)))), (8, float(sum((r["freight"] for r in REFUNDS), D(0)))), (9, float(sum((r["total"] for r in REFUNDS), D(0)))), (11, float(REFUND_TOTAL))]:
    L = get_column_letter(col); put(ws, 20, col, (f'=SUM({L}4:{L}19)', val), fmt=NUM2, bold=True)
autowidth(ws, [12, 12, 14, 16, 14, 12, 14, 14, 14, 12, 14, 34]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# deposit and merchant cash sheet
ws = wb.create_sheet("保证金抵扣返还")
mh = ["店铺", "店铺名称", "保证金余额", "扣款应付", "保证金抵扣", "保证金返还", "未覆盖扣款", "订单应付净额", "退款冲回", "退款后订单现金", "现金净额", "清算结论", "执行动作", "计入订单数", "E类订单数"]
ws.cell(1, 1, f"{ENTITY} · 保证金抵扣返还与逐店现金净额").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, (sid, name, dep) in enumerate(SHOP_ROWS, 4):
    m = MERCHANTS[sid]
    vals = [
        sid, name, float(m["deposit"]),
        (f'=SUMIF(\'清算说明\'!$B$14:$B$28,A{row},\'清算说明\'!$D$14:$D$28)', float(m["deduction"])),
        (f'=MIN(C{row},D{row})', float(m["used"])),
        (f'=ROUND(C{row}-E{row},2)', float(m["returned"])),
        (f'=MAX(D{row}-E{row},0)', float(m["shortfall"])),
        (f'=SUMIF(\'订单净额逐笔\'!$B$4:$B$43,A{row},\'订单净额逐笔\'!$O$4:$O$43)', float(m["order_payable"])),
        (f'=SUMIF(\'退款冲回明细\'!$B$4:$B$19,A{row},\'退款冲回明细\'!$K$4:$K$19)', float(m["refund"])),
        (f'=ROUND(H{row}-I{row},2)', float(m["order_cash"])),
        (f'=ROUND(J{row}+F{row}-G{row},2)', float(m["cash_net"])),
        (f'=IF(K{row}>=0,"付款","追款")', m["conclusion"]),
        (f'=IF(K{row}>=0,"按清算净额付款并归档","冻结付款并发起差额追回")', "按清算净额付款并归档" if m["cash_net"] >= 0 else "冻结付款并发起差额追回"),
        (f'=COUNTIFS(\'订单净额逐笔\'!$B$4:$B$43,A{row},\'订单净额逐笔\'!$N$4:$N$43,"计入")', m["eligible_count"]),
        (f'=COUNTIFS(\'订单净额逐笔\'!$B$4:$B$43,A{row},\'订单净额逐笔\'!$D$4:$D$43,"E")', m["e_count"]),
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if 3 <= j <= 11 else INT if j in (14, 15) else None)
put(ws, 9, 1, "合计", bold=True)
for col, val in [(3, float(DEPOSIT_TOTAL)), (4, float(DEDUCTION_TOTAL)), (5, float(DEPOSIT_USED_TOTAL)), (6, float(DEPOSIT_RETURN_TOTAL)), (7, float(SHORTFALL_TOTAL)), (8, float(ORDER_PAYABLE_TOTAL)), (9, float(REFUND_TOTAL)), (10, float(ORDER_CASH_TOTAL)), (11, float(CASH_NET_TOTAL)), (14, ELIGIBLE_COUNT), (15, CAT_CNT["E"])]:
    L = get_column_letter(col); put(ws, 9, col, (f'=SUM({L}4:{L}8)', val), fmt=NUM2 if col <= 11 else INT, bold=True)
put(ws, 11, 1, "付款商家数", bold=True); put(ws, 11, 2, ('=COUNTIF(L4:L8,"付款")', PAY_SHOP_COUNT), fmt=INT)
put(ws, 12, 1, "追款商家数", bold=True); put(ws, 12, 2, ('=COUNTIF(L4:L8,"追款")', REC_SHOP_COUNT), fmt=INT)
autowidth(ws, [12, 16, 14, 14, 14, 14, 14, 14, 14, 16, 14, 12, 34, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# reconciliation checks
ws = wb.create_sheet("现金净额勾稽")
kh = ["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"]
ws.cell(1, 1, f"{ENTITY} · 计数、金额与现金净额勾稽").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(kh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
    ("订单总数", "=COUNTA('订单净额逐笔'!A4:A43)", len(ORDERS), f"={len(ORDERS)}", len(ORDERS), "40笔全覆盖"),
    ("分类订单数", "=SUM('分类汇总'!B4:B8)", len(ORDERS), f"={len(ORDERS)}", len(ORDERS), "A/B/D/E/U互斥且全覆盖"),
    ("计入订单数", "=COUNTIF('订单净额逐笔'!N4:N43,\"计入\")", ELIGIBLE_COUNT, f"={ELIGIBLE_COUNT}", ELIGIBLE_COUNT, "A/E计入"),
    ("剔除订单数", "=COUNTIF('订单净额逐笔'!N4:N43,\"剔除\")", EXCLUDED_COUNT, f"={EXCLUDED_COUNT}", EXCLUDED_COUNT, "B/D/U剔除"),
    ("订单净额", "=SUM('订单净额逐笔'!M4:M43)", float(ORDER_TOTALS["net"]), "='分类汇总'!D9", float(ORDER_TOTALS["net"]), "明细=分类汇总"),
    ("计入应付净额", "=SUM('订单净额逐笔'!O4:O43)", float(ORDER_PAYABLE_TOTAL), "='保证金抵扣返还'!H9", float(ORDER_PAYABLE_TOTAL), "订单明细=店铺汇总"),
    ("退款流水数", "=COUNTA('退款冲回明细'!A4:A19)", len(REFUNDS), f"={len(REFUNDS)}", len(REFUNDS), "16笔退款流水"),
    ("确认退款笔数", "=COUNTIF('退款冲回明细'!J4:J19,\"是\")", len(RECOGNIZED_REFUNDS), f"={len(RECOGNIZED_REFUNDS)}", len(RECOGNIZED_REFUNDS), "状态与截止日双条件"),
    ("确认退款金额", "='退款冲回明细'!K20", float(REFUND_TOTAL), "='保证金抵扣返还'!I9", float(REFUND_TOTAL), "退款明细=店铺汇总"),
    ("本批订单退款", "=SUM('订单净额逐笔'!P4:P43)", float(CURRENT_REFUND_TOTAL), "='分类汇总'!F9", float(CURRENT_REFUND_TOTAL), "仅当前40笔订单"),
    ("历史退款金额", "='退款冲回明细'!K20-SUM('订单净额逐笔'!P4:P43)", float(HISTORY_REFUND_TOTAL), "='分类汇总'!B12", float(HISTORY_REFUND_TOTAL), "历史已结算桥接"),
    ("保证金余额", "='保证金抵扣返还'!C9", float(DEPOSIT_TOTAL), "=SUM('清算说明'!C32:C36)", float(DEPOSIT_TOTAL), "店铺表=保证金快照"),
    ("扣款应付", "='保证金抵扣返还'!D9", float(DEDUCTION_TOTAL), "=SUM('清算说明'!D14:D28)", float(DEDUCTION_TOTAL), "店铺表=扣款快照"),
    ("保证金分解", "='保证金抵扣返还'!E9+'保证金抵扣返还'!F9", float(DEPOSIT_TOTAL), "='保证金抵扣返还'!C9", float(DEPOSIT_TOTAL), "抵扣+返还=余额"),
    ("现金净额桥接", "='保证金抵扣返还'!H9-'保证金抵扣返还'!I9+'保证金抵扣返还'!F9-'保证金抵扣返还'!G9", float(CASH_NET_TOTAL), "='保证金抵扣返还'!K9", float(CASH_NET_TOTAL), "订单-退款+返还-未覆盖=现金净额"),
    ("付款商家数", "=COUNTIF('保证金抵扣返还'!L4:L8,\"付款\")", PAY_SHOP_COUNT, f"={PAY_SHOP_COUNT}", PAY_SHOP_COUNT, "非负现金净额付款"),
    ("追款商家数", "=COUNTIF('保证金抵扣返还'!L4:L8,\"追款\")", REC_SHOP_COUNT, f"={REC_SHOP_COUNT}", REC_SHOP_COUNT, "负现金净额追款"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=NUM2); put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f'=ROUND(B{row}-C{row},2)', 0), fmt=NUM2); put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过")); put(ws, row, 6, note)
autowidth(ws, [24, 22, 22, 14, 12, 54]); wrap_all(ws, 1)

# notes and source snapshots used by formulas
ws = wb.create_sheet("清算说明")
ws.cell(1, 1, f"{ENTITY} · 清算说明与源数据快照").font = TF; ws.merge_cells("A1:F1")
notes = [
    ("分类口径", "A/E计入本期；B/D/U剔除或冻结"),
    ("净额公式", "订单金额-佣金-支付手续费-物流补贴成本+平台补贴收入+调整金额"),
    ("退款口径", "已确认且申请日期不晚于冻结日进入本期"),
    ("保证金", "扣款先抵扣保证金；余额返还；不足部分扣减现金"),
    ("现金净额", "订单应付净额-退款冲回+保证金返还-未覆盖扣款"),
    ("舍入", "Decimal+ROUND_HALF_UP；金额保留2位"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, (a, b) in enumerate(notes, 4): put(ws, row, 1, a); put(ws, row, 2, b)
put(ws, 12, 1, "扣款明细快照", bold=True)
for j, h in enumerate(["扣款ID", "店铺", "扣款类型", "金额", "说明"], 1): put(ws, 13, j, h, bold=True, fill=HDR)
for row, (did, sid, typ, amt, note) in enumerate(DEDUCTION_ROWS, 14):
    for j, v in enumerate([did, sid, typ, float(money(amt)), note], 1): put(ws, row, j, v, fmt=NUM2 if j == 4 else None)
put(ws, 30, 1, "保证金快照", bold=True)
for j, h in enumerate(["店铺", "店铺名称", "保证金余额"], 1): put(ws, 31, j, h, bold=True, fill=HDR)
for row, (sid, name, dep) in enumerate(SHOP_ROWS, 32):
    for j, v in enumerate([sid, name, float(DEPOSITS[sid])], 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else None)
put(ws, 38, 1, "费率快照", bold=True)
for j, h in enumerate(["商品类目", "佣金费率", "支付费率", "说明"], 1): put(ws, 39, j, h, bold=True, fill=HDR)
for row, (cat, rate) in enumerate(RATES.items(), 40):
    for j, v in enumerate([cat, float(rate), float(PAY_RATE), "分别按订单金额ROUND至2位"], 1): put(ws, row, j, v, fmt="0.000%" if j in (2, 3) else None)
put(ws, 45, 1, "分类定义快照", bold=True)
for j, h in enumerate(["分类", "定义"], 1): put(ws, 46, j, h, bold=True, fill=HDR)
for row, cls in enumerate(CATEGORY_ORDER, 47): put(ws, row, 1, cls); put(ws, row, 2, CATEGORY_DESC[cls])
autowidth(ws, [24, 46, 18, 16, 54, 20]); wrap_all(ws, 1)

# save and independent readback
name = "清退结算批次待结款项与现金净额清算报告.xlsx"; path = os.path.join(DEL, name); formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, date): got = to_excel(got)
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute core decision fields from read-back values, not generation objects.
s = wv["订单净额逐笔"]
for row in range(4, 44):
    net = money(D(str(s.cell(row, 5).value)) - D(str(s.cell(row, 7).value)) - D(str(s.cell(row, 9).value)) - D(str(s.cell(row, 10).value)) + D(str(s.cell(row, 11).value)) + D(str(s.cell(row, 12).value)))
    assert money(net) == money(D(str(s.cell(row, 13).value))), (row, net, s.cell(row, 13).value)
    expected_flag = "计入" if s.cell(row, 4).value in ("A", "E") else "剔除"
    assert s.cell(row, 14).value == expected_flag
    assert money(D(str(s.cell(row, 15).value)) - D(str(s.cell(row, 16).value))) == money(D(str(s.cell(row, 17).value)))
m = wv["保证金抵扣返还"]
for row in range(4, 9):
    depv, dedv, usedv = map(lambda x: D(str(x)), (m.cell(row, 3).value, m.cell(row, 4).value, m.cell(row, 5).value))
    assert usedv == min(depv, dedv)
    assert money(depv - usedv) == money(D(str(m.cell(row, 6).value)))
    assert money(max(dedv - usedv, D(0))) == money(D(str(m.cell(row, 7).value)))
    cash = money(D(str(m.cell(row, 10).value)) + D(str(m.cell(row, 6).value)) - D(str(m.cell(row, 7).value)))
    assert cash == money(D(str(m.cell(row, 11).value)))
    assert m.cell(row, 12).value == ("付款" if cash >= 0 else "追款")
assert all(wv["现金净额勾稽"].cell(r, 4).value == 0 for r in range(4, 21))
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

# ---------- stats, docs and forbidden-brand scan ----------
CAT_COUNT_DIFF = sum(CAT_CNT.values()) - len(ORDERS)
ELIGIBLE_COUNT_DIFF = ELIGIBLE_COUNT + EXCLUDED_COUNT - len(ORDERS)
CLASS_NET_DIFF = sum((CAT_STATS[c]["net"] for c in CATEGORY_ORDER), D(0)) - ORDER_TOTALS["net"]
PAYABLE_DIFF = ORDER_TOTALS["payable_net"] - ORDER_PAYABLE_TOTAL
REFUND_SPLIT_DIFF = CURRENT_REFUND_TOTAL + HISTORY_REFUND_TOTAL - REFUND_TOTAL
MERCHANT_REFUND_DIFF = sum((x["refund"] for x in MERCHANTS.values()), D(0)) - REFUND_TOTAL
DEPOSIT_SPLIT_DIFF = DEPOSIT_USED_TOTAL + DEPOSIT_RETURN_TOTAL - DEPOSIT_TOTAL
CASH_BRIDGE_DIFF = money(ORDER_PAYABLE_TOTAL - REFUND_TOTAL + DEPOSIT_RETURN_TOTAL - SHORTFALL_TOTAL) - CASH_NET_TOTAL
MERCHANT_CASH_DIFF = sum((x["cash_net"] for x in MERCHANTS.values()), D(0)) - CASH_NET_TOTAL
CLOSURE_DIFFS = {
    "category_count": CAT_COUNT_DIFF,
    "eligible_excluded_count": ELIGIBLE_COUNT_DIFF,
    "class_net": CLASS_NET_DIFF,
    "payable_net": PAYABLE_DIFF,
    "refund_split": REFUND_SPLIT_DIFF,
    "merchant_refund": MERCHANT_REFUND_DIFF,
    "deposit_split": DEPOSIT_SPLIT_DIFF,
    "cash_bridge": CASH_BRIDGE_DIFF,
    "merchant_cash": MERCHANT_CASH_DIFF,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS
TODAY = date.today().isoformat()
cat_counts_text = "/".join(str(CAT_CNT[c]) for c in CATEGORY_ORDER)
ref_ids_text = "、".join(r["id"] for r in RECOGNIZED_REFUNDS)
cash_text = "；".join(f'{sid} {m["cash_net"]:.2f}' for sid, m in MERCHANTS.items())
ability_text = "订单净额逐笔计算 \\|\\|\\| A/B/D/E/U分类汇总 \\|\\|\\| 退款冲回识别 \\|\\|\\| 保证金抵扣返还测算 \\|\\|\\| 现金净额与清算结论判定 \\|\\|\\| 清算勾稽核对 [6/6]"
task_md = f'''---
title: 计算商家待结款项 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 计算商家待结款项 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 计算商家待结款项 |
| 对应岗位 | 平台清退专员、商家结算专员、风控运营专员、合规专员、财务结算专员、商家运营经理 |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby平台清退结算批次{BATCH_ID}。冻结时点为2026-11-30 18:00，对象是{len(MERCHANTS)}家清退店铺、{len(ORDERS)}笔订单、{len(REFUNDS)}笔退款流水和{len(DEDUCTION_ROWS)}笔扣款。任务链路为订单净额逐笔计算→A/B/D/E/U分类→退款冲回识别→保证金抵扣返还→逐店现金净额→批次清算勾稽。

## 与同波其他题区隔

- 本题是清退结算批次的**资金计算题**，不是清退条件核验、未结订单识别或清退方案生成。
- 核心对象是订单金额、费用、退款、保证金和扣款，不判断商家是否满足清退条件。
- A/B/D/E/U是资金可结范围分类；只有A/E进入本期订单应付，B/D/U不进入现金净额。
- 退款区分本批订单与历史已结算；保证金抵扣与未覆盖扣款不得重复扣减。
- 场景锚点为清退结算批次，不是商品审核、广告投放或客服赔付。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组一契约；`ability_options` 逐字采用 P1 组三契约；`ability_pick=[0,1,2,3,4,5]`。能力串保留原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 订单：{len(ORDERS)}笔；A/B/D/E/U={cat_counts_text}；计入{ELIGIBLE_COUNT}笔，剔除{EXCLUDED_COUNT}笔。
- 订单总额{ORDER_TOTALS['gross']:.2f}，佣金{ORDER_TOTALS['commission']:.2f}，支付手续费{ORDER_TOTALS['payment']:.2f}，订单净额{ORDER_TOTALS['net']:.2f}。
- 本期订单应付净额{ORDER_PAYABLE_TOTAL:.2f}。
- 退款流水{len(REFUNDS)}笔；确认冲回{len(RECOGNIZED_REFUNDS)}笔，金额{REFUND_TOTAL:.2f}；本批订单{CURRENT_REFUND_TOTAL:.2f}，历史已结算{HISTORY_REFUND_TOTAL:.2f}。
- 保证金余额{DEPOSIT_TOTAL:.2f}，扣款应付{DEDUCTION_TOTAL:.2f}，保证金抵扣{DEPOSIT_USED_TOTAL:.2f}，返还{DEPOSIT_RETURN_TOTAL:.2f}，未覆盖扣款{SHORTFALL_TOTAL:.2f}。
- 现金净额：{cash_text}；合计{CASH_NET_TOTAL:.2f}。
- 清算结论：付款{PAY_SHOP_COUNT}家，追款{REC_SHOP_COUNT}家；现金桥接差{CASH_BRIDGE_DIFF:.2f}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_清退结算任务书与分类规则.xlsx、附件02_清退订单流水明细.xlsx、附件03_退款售后冲回台账.xlsx、附件04_保证金与扣款台账.xlsx、附件05_结算参数与勾稽口径.xlsx
- `deliverables/`（1）：清退结算批次待结款项与现金净额清算报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)
doc_md = f'''---
title: 计算商家待结款项 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 计算商家待结款项

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 计算商家待结款项 |
| 场景 | 清退结算批次：订单净额逐笔、A/B/D/E/U分类、退款冲回、保证金抵扣返还、现金净额清算勾稽 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：订单净额逐笔计算、A/B/D/E/U分类汇总、退款冲回识别、保证金抵扣返还测算、现金净额与清算结论判定、清算勾稽核对。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-30 18:00；计划付款日：2026-12-05。
- 对象：{len(MERCHANTS)}家清退店铺、{len(ORDERS)}笔订单、{len(REFUNDS)}笔退款流水、{len(DEDUCTION_ROWS)}笔扣款。
- 订单净额=订单金额-佣金-支付手续费-物流补贴成本+平台补贴收入+调整金额。
- A/E计入本期订单应付；B/D/U剔除。退款须同时满足已确认和不晚于冻结日。
- 保证金先抵扣扣款；余额返还；不足部分作为未覆盖扣款扣减现金。
- 现金净额=订单应付净额-退款冲回+保证金返还-未覆盖扣款。

## 与同波题目的实质区隔

| 维度 | 本题T4 | T1核验清退条件 | T2/T3生成清退方案 | T5识别未结订单 |
|---|---|---|---|---|
| 核心对象 | 资金与清算批次 | 清退条件证据 | 处置路径和节点 | 订单履约状态 |
| 输出 | 待结款项与现金净额 | 是否满足清退条件 | 强制/协商方案 | 未结订单清单 |
| 关键计算 | 净额、冲回、保证金、勾稽 | 要件核验 | 系数和节点编排 | 分类统计 |
| 结论 | 付款/追款 | 通过/不通过 | 执行方案 | 清零缺口 |

## 关键数字（stats.json实算）

- A/B/D/E/U={CAT_CNT['A']}/{CAT_CNT['B']}/{CAT_CNT['D']}/{CAT_CNT['E']}/{CAT_CNT['U']}，合计{sum(CAT_CNT.values())}，闭合差{CAT_COUNT_DIFF}。
- 计入{ELIGIBLE_COUNT}笔、剔除{EXCLUDED_COUNT}笔；订单净额{ORDER_TOTALS['net']:.2f}，本期订单应付净额{ORDER_PAYABLE_TOTAL:.2f}。
- 确认退款{len(RECOGNIZED_REFUNDS)}笔：{ref_ids_text}；金额{REFUND_TOTAL:.2f}，其中本批{CURRENT_REFUND_TOTAL:.2f}、历史{HISTORY_REFUND_TOTAL:.2f}。
- 保证金：余额{DEPOSIT_TOTAL:.2f}、扣款{DEDUCTION_TOTAL:.2f}、抵扣{DEPOSIT_USED_TOTAL:.2f}、返还{DEPOSIT_RETURN_TOTAL:.2f}、未覆盖{SHORTFALL_TOTAL:.2f}。
- 逐店现金净额：{cash_text}；批次合计{CASH_NET_TOTAL:.2f}。
- 清算结论：付款{PAY_SHOP_COUNT}家、追款{REC_SHOP_COUNT}家；SH-02现金净额{MERCHANTS['SH-02']['cash_net']:.2f}。
- 勾稽差：现金桥接{CASH_BRIDGE_DIFF:.2f}；保证金分解{DEPOSIT_SPLIT_DIFF:.2f}；退款拆分{REFUND_SPLIT_DIFF:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_清退结算任务书与分类规则.xlsx、附件02_清退订单流水明细.xlsx、附件03_退款售后冲回台账.xlsx、附件04_保证金与扣款台账.xlsx、附件05_结算参数与勾稽口径.xlsx
- deliverables/：清退结算批次待结款项与现金净额清算报告.xlsx（{len(wb.sheetnames)}表）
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
stats = {
    "tid": TID, "generated_date": TODAY, "batch_id": BATCH_ID, "cutoff_date": CUTOFF.isoformat(), "pay_date": PAY_DATE.isoformat(),
    "merchant_total": len(MERCHANTS), "order_total": len(ORDERS), "refund_row_total": len(REFUNDS), "deduction_row_total": len(DEDUCTION_ROWS),
    "category_counts": {c: CAT_CNT[c] for c in CATEGORY_ORDER},
    "category_percentages": {c: CAT_CNT[c] / len(ORDERS) for c in CATEGORY_ORDER},
    "category_percentages_pct6": {c: f"{CAT_CNT[c] / len(ORDERS) * 100:.6f}%" for c in CATEGORY_ORDER},
    "category_ids": {c: [o["id"] for o in ORDERS if o["cls"] == c] for c in CATEGORY_ORDER},
    "category_stats": {c: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in CAT_STATS[c].items()} for c in CATEGORY_ORDER},
    "eligible_order_count": ELIGIBLE_COUNT, "excluded_order_count": EXCLUDED_COUNT,
    "order_totals": {k: float(v) for k, v in ORDER_TOTALS.items()},
    "order_payable_total": float(ORDER_PAYABLE_TOTAL),
    "refund_recognized_count": len(RECOGNIZED_REFUNDS), "refund_recognized_ids": [r["id"] for r in RECOGNIZED_REFUNDS],
    "refund_total": float(REFUND_TOTAL), "current_order_refund_total": float(CURRENT_REFUND_TOTAL), "history_refund_total": float(HISTORY_REFUND_TOTAL),
    "refund_not_counted_ids": [r["id"] for r in REFUNDS if not r["recognized"]],
    "deposit_total": float(DEPOSIT_TOTAL), "deduction_total": float(DEDUCTION_TOTAL), "deposit_used_total": float(DEPOSIT_USED_TOTAL),
    "deposit_return_total": float(DEPOSIT_RETURN_TOTAL), "uncovered_deduction_total": float(SHORTFALL_TOTAL),
    "cash_net_total": float(CASH_NET_TOTAL), "pay_shop_count": PAY_SHOP_COUNT, "recovery_shop_count": REC_SHOP_COUNT,
    "merchant_summary": {sid: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in m.items() if k not in ("shop", "name", "conclusion")} | {"conclusion": m["conclusion"]} for sid, m in MERCHANTS.items()},
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
}
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "category_counts": stats["category_counts"], "order_payable_total": stats["order_payable_total"], "refund_total": stats["refund_total"], "cash_net_total": stats["cash_net_total"]}, ensure_ascii=False))
