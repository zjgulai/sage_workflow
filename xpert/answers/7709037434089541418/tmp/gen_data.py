#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037434089541418 目标招商名单筛选、边界判例与递补机制。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037434089541418"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ANALYSIS_DATE = date(2026, 12, 18)
SCORE_FREEZE_DATE = date(2026, 12, 10)
TARGET_SEATS = 12
PASSLINE = Decimal("80.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{(D(x) * D(100)).quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)}%"
def rate(n, d): return D(n) / D(d) if d else Decimal("0")
def declit(x): return format(D(x).normalize(), "f")
def fmoney(x): return f"{float(x):,.2f}"

# ---------- input universe ----------
CAT_ORDER = ["纸尿裤/拉拉裤", "奶粉/辅食", "喂养用品", "洗护护肤", "玩具/早教", "孕产/出行"]
# 类目、供给缺口件数、缺口等级、每类递补席位。缺口结论来自上轮招商供给缺口分析。
CAT_INPUTS = [
    ("纸尿裤/拉拉裤", 146000, "P0紧急缺口", 1),
    ("奶粉/辅食", 98000, "P1重点缺口", 1),
    ("喂养用品", 101000, "P1重点缺口", 1),
    ("洗护护肤", 97000, "P2关注缺口", 1),
    ("玩具/早教", 104000, "P1重点缺口", 1),
    ("孕产/出行", 54000, "P2关注缺口", 1),
]
WEIGHTS = {
    "brand": Decimal("0.25"),
    "supply": Decimal("0.25"),
    "price": Decimal("0.20"),
    "service": Decimal("0.20"),
    "cooperation": Decimal("0.10"),
}
assert sum(WEIGHTS.values()) == Decimal("1.00")

# 商家ID、名称、类目、区域、年供货能力、品牌类型、品牌力、供给能力、价格力、服务能力、配合度、售假前科、资质造假、黑名单关联。
CANDIDATE_ROWS = [
    ("NB-01", "杭州安禾母婴用品有限公司", "纸尿裤/拉拉裤", "杭州", 420000, "自有品牌", 98, 94, 98, 84, 71, 0, 0, 0),
    ("NB-02", "苏州柔芯护理用品有限公司", "纸尿裤/拉拉裤", "苏州", 350000, "一级授权", 78, 98, 93, 92, 70, 0, 0, 0),
    ("NB-03", "宁波云杉卫生用品有限公司", "纸尿裤/拉拉裤", "宁波", 260000, "工厂自有品牌", 70, 92, 94, 77, 98, 0, 0, 0),
    ("NB-04", "合肥晨露母婴用品有限公司", "纸尿裤/拉拉裤", "合肥", 220000, "二级授权", 84, 70, 98, 74, 91, 0, 0, 0),
    ("NB-05", "广州贝衡卫生用品有限公司", "纸尿裤/拉拉裤", "广州", 500000, "自有品牌", 96, 92, 98, 96, 72, 1, 0, 0),
    ("MF-01", "上海禾婴营养科技有限公司", "奶粉/辅食", "上海", 310000, "自有品牌", 98, 98, 90, 70, 90, 0, 0, 0),
    ("MF-02", "无锡初乳优品食品有限公司", "奶粉/辅食", "无锡", 240000, "一级授权", 97, 85, 80, 90, 70, 0, 0, 0),
    ("MF-03", "嘉兴蓝谷营养食品有限公司", "奶粉/辅食", "嘉兴", 260000, "一级授权", 98, 88, 70, 85, 90, 0, 0, 0),
    ("MF-04", "南京麦芽婴童食品有限公司", "奶粉/辅食", "南京", 180000, "二级授权", 70, 98, 75, 72, 96, 0, 0, 0),
    ("MF-05", "温州禾苗辅食供应链有限公司", "奶粉/辅食", "温州", 150000, "区域品牌", 70, 89, 75, 77, 98, 0, 0, 0),
    ("FD-01", "湖州安盈喂养用品有限公司", "喂养用品", "湖州", 210000, "自有品牌", 94, 70, 98, 97, 90, 0, 0, 0),
    ("FD-02", "金华启辰婴童用品有限公司", "喂养用品", "金华", 190000, "一级授权", 87, 97, 98, 72, 70, 0, 0, 0),
    ("FD-03", "常州蓝奶瓶装制品有限公司", "喂养用品", "常州", 130000, "二级授权", 70, 98, 70, 84, 72, 0, 0, 0),
    ("FD-04", "南通春雨喂养用品有限公司", "喂养用品", "南通", 120000, "区域品牌", 70, 97, 78, 76, 74, 0, 0, 0),
    ("FD-05", "台州远帆婴童用品有限公司", "喂养用品", "台州", 230000, "一级授权", 78, 98, 83, 87, 70, 0, 0, 1),
    ("SK-01", "上海沐芽生物科技有限公司", "洗护护肤", "上海", 260000, "自有品牌", 80, 88, 98, 97, 70, 0, 0, 0),
    ("SK-02", "杭州溪云洗护用品有限公司", "洗护护肤", "杭州", 230000, "一级授权", 70, 98, 98, 84, 76, 0, 0, 0),
    ("SK-03", "苏州木棉婴童护理有限公司", "洗护护肤", "苏州", 170000, "二级授权", 73, 95, 81, 70, 98, 0, 0, 0),
    ("SK-04", "宁波海岚生物科技有限公司", "洗护护肤", "宁波", 160000, "区域品牌", 74, 98, 70, 76, 88, 0, 0, 0),
    ("SK-05", "广州澄一婴童护理有限公司", "洗护护肤", "广州", 250000, "一级授权", 98, 70, 93, 78, 78, 0, 1, 0),
    ("TY-01", "深圳星桥早教用品有限公司", "玩具/早教", "深圳", 200000, "自有品牌", 97, 95, 86, 70, 98, 0, 0, 0),
    ("TY-02", "东莞启智玩具有限公司", "玩具/早教", "东莞", 180000, "一级授权", 98, 82, 70, 86, 78, 0, 0, 0),
    ("TY-03", "杭州拾光亲子用品有限公司", "玩具/早教", "杭州", 140000, "二级授权", 84, 70, 98, 82, 85, 0, 0, 0),
    ("TY-04", "温州积木云玩具有限公司", "玩具/早教", "温州", 110000, "区域品牌", 73, 71, 98, 71, 82, 0, 0, 0),
    ("TY-05", "厦门橙意早教用品有限公司", "玩具/早教", "厦门", 150000, "一级授权", 98, 80, 75, 70, 85, 0, 0, 0),
    ("MAT-01", "上海云途母婴出行用品有限公司", "孕产/出行", "上海", 170000, "自有品牌", 98, 94, 70, 81, 98, 0, 0, 0),
    ("MAT-02", "苏州鹿鸣出行用品有限公司", "孕产/出行", "苏州", 160000, "一级授权", 93, 89, 70, 98, 79, 0, 0, 0),
    ("MAT-03", "南京暖阳孕产用品有限公司", "孕产/出行", "南京", 130000, "二级授权", 93, 79, 96, 70, 98, 0, 0, 0),
    ("MAT-04", "杭州青禾母婴用品有限公司", "孕产/出行", "杭州", 150000, "区域品牌", 76, 98, 70, 85, 85, 0, 0, 0),
    ("MAT-05", "宁波风铃出行用品有限公司", "孕产/出行", "宁波", 100000, "二级授权", 98, 71, 79, 70, 79, 0, 0, 0),
]

EVIDENCE_SPECIAL = {
    "NB-05": ("FAKE-2025-041", "", "", "平台抽检确认售假并完成清退，记录仍在36个月观察期内"),
    "FD-05": ("", "", "BLA-2026-018", "控股股东与黑名单主体共用收款账户，构成直接关联"),
    "SK-05": ("", "FOR-2026-009", "", "商标授权链所附检测报告编号伪造，第三方核验确认"),
}

# ---------- deterministic derivation ----------
TOTAL_GAP = sum(r[1] for r in CAT_INPUTS)
assert TOTAL_GAP == 600000
CATS = {}
for cat, gap, grade, replacement in CAT_INPUTS:
    share = D(gap) / D(TOTAL_GAP)
    raw_seats = share * D(TARGET_SEATS)
    quota = int(raw_seats.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    CATS[cat] = dict(cat=cat, gap=gap, grade=grade, replacement=replacement, share=share,
                     raw_seats=raw_seats, quota=quota)
assert sum(v["quota"] for v in CATS.values()) == TARGET_SEATS
assert [CATS[c]["quota"] for c in CAT_ORDER] == [3, 2, 2, 2, 2, 1]
REPLACEMENT_SEATS_TOTAL = sum(v["replacement"] for v in CATS.values())
assert REPLACEMENT_SEATS_TOTAL == 6

CANDIDATES = []
for seq, row in enumerate(CANDIDATE_ROWS, 1):
    (mid, name, cat, region, capacity, brand_type, brand, supply, price, service, coop,
     fake, forgery, blacklist) = row
    score = q2(D(brand) * WEIGHTS["brand"] + D(supply) * WEIGHTS["supply"] + D(price) * WEIGHTS["price"] +
               D(service) * WEIGHTS["service"] + D(coop) * WEIGHTS["cooperation"])
    veto = 1 if fake or forgery or blacklist else 0
    veto_reason = "售假前科" if fake else "资质造假" if forgery else "黑名单关联" if blacklist else "无"
    eligible = 1 if veto == 0 and score >= PASSLINE else 0
    fake_e, forgery_e, black_e, evidence_note = EVIDENCE_SPECIAL.get(mid, ("", "", "", "三项一票否决核验未见确证"))
    CANDIDATES.append(dict(seq=seq, id=mid, name=name, cat=cat, region=region, capacity=capacity, brand_type=brand_type,
                           brand=brand, supply=supply, price=price, service=service, cooperation=coop,
                           fake=fake, forgery=forgery, blacklist=blacklist, score=score, veto=veto,
                           veto_reason=veto_reason, eligible=eligible, fake_evidence=fake_e,
                           forgery_evidence=forgery_e, blacklist_evidence=black_e, evidence_note=evidence_note))
assert len(CANDIDATES) == 30

# 类目内只对合格候选排序。排序键：加权总分降序、服务能力降序、供给能力降序、商家序号升序。
by_cat = defaultdict(list)
for m in CANDIDATES:
    by_cat[m["cat"]].append(m)
for cat in CAT_ORDER:
    elig = [m for m in by_cat[cat] if m["eligible"] == 1]
    elig.sort(key=lambda x: (-float(x["score"]), -x["service"], -x["supply"], x["seq"]))
    for rank, m in enumerate(elig, 1):
        m["rank"] = rank
    for m in by_cat[cat]:
        if m["eligible"] == 0:
            m["rank"] = 99

eligible_tie_counts = Counter((m["cat"], m["score"]) for m in CANDIDATES if m["eligible"] == 1)
for m in CANDIDATES:
    catinfo = CATS[m["cat"]]
    if m["veto"]:
        result = "淘汰"
        reason = "一票否决"
    elif m["score"] < PASSLINE:
        result = "淘汰"
        reason = "低于合格线"
    elif m["rank"] <= catinfo["quota"]:
        result = "入选"
        reason = "类目名额内"
    elif m["rank"] <= catinfo["quota"] + catinfo["replacement"]:
        result = "递补"
        reason = "递补队列"
    else:
        result = "淘汰"
        reason = "名额外淘汰"
    tie_boundary = (m["eligible"] == 1 and eligible_tie_counts[(m["cat"], m["score"])] > 1 and
                    catinfo["quota"] <= m["rank"] <= catinfo["quota"] + catinfo["replacement"])
    if tie_boundary:
        boundary = "同分名额边界"
    elif m["veto"] == 0 and m["score"] == PASSLINE:
        boundary = "恰压线合格"
    elif m["veto"] == 0 and PASSLINE - Decimal("0.05") <= m["score"] < PASSLINE:
        boundary = "临界未达标"
    elif m["veto"] == 1 and m["score"] >= Decimal("84.00"):
        boundary = "高分否决判例"
    elif m["eligible"] == 1 and m["rank"] == catinfo["quota"]:
        boundary = "名额末位"
    elif m["eligible"] == 1 and m["rank"] == catinfo["quota"] + catinfo["replacement"]:
        boundary = "递补末位"
    else:
        boundary = ""
    m.update(result=result, reason=reason, boundary=boundary, tie_boundary=tie_boundary,
             quota=catinfo["quota"], replacement=catinfo["replacement"])

RESULT_CNT = Counter(m["result"] for m in CANDIDATES)
REASON_CNT = Counter(m["reason"] for m in CANDIDATES)
VETO_CNT = sum(m["veto"] for m in CANDIDATES)
ELIGIBLE_CNT = sum(m["eligible"] for m in CANDIDATES)
CANDIDATE_TOTAL = len(CANDIDATES)
SELECTED_CNT = RESULT_CNT["入选"]
ALTERNATE_CNT = RESULT_CNT["递补"]
ELIMINATED_CNT = RESULT_CNT["淘汰"]
assert (CANDIDATE_TOTAL, ELIGIBLE_CNT, VETO_CNT) == (30, 23, 3)
assert (SELECTED_CNT, ALTERNATE_CNT, ELIMINATED_CNT) == (12, 6, 12)
assert SELECTED_CNT + ALTERNATE_CNT + ELIMINATED_CNT == CANDIDATE_TOTAL
assert REASON_CNT["一票否决"] == 3 and REASON_CNT["低于合格线"] == 4 and REASON_CNT["名额外淘汰"] == 5
assert sum(1 for m in CANDIDATES if m["boundary"] == "同分名额边界") == 2
assert sum(1 for m in CANDIDATES if m["boundary"] == "恰压线合格") == 1

for cat in CAT_ORDER:
    rows = by_cat[cat]
    CATS[cat].update(
        candidates=len(rows),
        eligible=sum(m["eligible"] for m in rows),
        selected=sum(1 for m in rows if m["result"] == "入选"),
        alternate=sum(1 for m in rows if m["result"] == "递补"),
        eliminated=sum(1 for m in rows if m["result"] == "淘汰"),
        veto=sum(m["veto"] for m in rows),
        eligible_unallocated=sum(1 for m in rows if m["eligible"] == 1 and m["result"] == "淘汰"),
    )
    assert CATS[cat]["selected"] + CATS[cat]["alternate"] + CATS[cat]["eliminated"] == CATS[cat]["candidates"]

SCORE_TOTAL = sum((m["score"] for m in CANDIDATES), Decimal("0.00"))
SCORE_AVG = q6(SCORE_TOTAL / D(CANDIDATE_TOTAL))
SCORE_AVG_FLOAT = sum(float(m["score"]) for m in CANDIDATES) / CANDIDATE_TOTAL
SELECTED_SCORE_SUM = sum((m["score"] for m in CANDIDATES if m["result"] == "入选"), Decimal("0.00"))
ALTERNATE_SCORE_SUM = sum((m["score"] for m in CANDIDATES if m["result"] == "递补"), Decimal("0.00"))
SELECTED = sorted([m for m in CANDIDATES if m["result"] == "入选"], key=lambda x: (CAT_ORDER.index(x["cat"]), x["rank"]))
ALTERNATES = sorted([m for m in CANDIDATES if m["result"] == "递补"], key=lambda x: (CAT_ORDER.index(x["cat"]), x["rank"]))
LIST_ROWS = SELECTED + ALTERNATES
assert len(SELECTED) == 12 and len(ALTERNATES) == 6 and len(LIST_ROWS) == 18

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, RATIO6 = "0.00", "0.000000%", "#,##0", "0.000000"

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

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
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
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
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
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, datetime):
            return raw.timestamp() / 86400 + 25569
        if isinstance(raw, date):
            return (raw - date(1899, 12, 30)).days
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
RULES = [
    ("R-01", "候选池边界", "候选池共30家，按6个母婴类目分组；同商家不跨类目重复计入", "以附件02商家ID为准"),
    ("R-02", "一票否决", "售假前科、资质造假、黑名单关联任一确证即淘汰；不因总分高而豁免", "证据以附件03为准"),
    ("R-03", "五维加权评分", "加权总分=品牌力×25%+供给能力×25%+价格力×20%+服务能力×20%+配合度×10%", "得分保留2位小数"),
    ("R-04", "合格线", "加权总分≥80.00且无一票否决为合格候选；79.95为临界未达标判例", "阈值下沿含"),
    ("R-05", "类目名额", "目标名单总席位12个，按类目供给缺口件数占比分配并四舍五入取整", "分配名额合计必须等于12"),
    ("R-06", "类目内排序", "合格候选按加权总分降序；同分依次比较服务能力、供给能力、商家序号升序", "同分判例不得随机排序"),
    ("R-07", "入选与递补", "类目内排名≤分配名额为入选；其后1名为递补；每类递补席位1个", "递补队列不跨类目自动挪用"),
    ("R-08", "递补激活", "入选者放弃、5个工作日未确认、新增否决证据、资质复核失败或名额扩容时按顺位激活", "激活前必须重跑一票否决"),
    ("R-09", "计数闭合", "入选+递补+淘汰=候选总数；各类目计数合计=30；名额合计=12；递补合计=6", "所有勾稽差=0"),
    ("R-10", "精度口径", "百分比保留6位小数；评分用Decimal+ROUND_HALF_UP；公式缓存必须可回读", "交付物回读零误差"),
]

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "任务书", f"{ENTITY} · 目标商家名单筛选任务书", ["项目", "内容"], [
    ["任务主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["筛选基准日", ANALYSIS_DATE],
    ["评分冻结日", SCORE_FREEZE_DATE],
    ["任务目标", "根据招商供给缺口结论，从30家候选商家中形成目标招商名单、递补队列和淘汰说明"],
    ["输入范围", "附件02提供候选主档；附件03提供一票否决证据；附件04提供五维评分证据；附件05提供缺口和名额参数"],
    ["输出", "目标招商名单筛选与递补机制报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 112], {2: "yyyy-mm-dd"})
sheet_table(wb, "筛选边界", f"{ENTITY} · 目标商家筛选边界", ["边界类型", "纳入口径", "排除/限制"], [
    ["商家边界", "已进入候选池且类目归属明确的30家商家", "不新增池外商家，不把候选池当作招商承诺"],
    ["证据边界", "评分冻结日前已确证的售假、资质、黑名单证据", "未确证线索只进入观察，不直接否决"],
    ["评分边界", "五维评分只用于合格候选排序", "一票否决优先于任何分数"],
    ["名额边界", "按类目供给缺口分配12个目标席位，每类1个递补席位", "递补不跨类目自动挪用"],
    ["后续流程边界", "输出招商目标名单与递补机制", "不替代入驻审批、资质审核、签约材料核验"],
], [18, 82, 62])
sheet_table(wb, "验收口径", f"{ENTITY} · 验收与勾稽要求", ["验收项", "要求"], [
    ["计数闭合", "入选、递补、淘汰三类互斥且合计等于候选总数30"],
    ["名额闭合", "6个类目分配名额合计等于目标席位12；递补席位合计等于6"],
    ["边界判例", "80.00恰压线必须合格；同分末位必须按服务能力、供给能力、序号顺序裁决"],
    ["否决优先", "售假前科、资质造假、黑名单关联商家即使高分也必须淘汰"],
    ["平台能力选项数量/顺序以领取时为准", "不得在答案包内自行增删能力选项"],
], [28, 118])
wb.save(os.path.join(ATT, "附件01_目标商家筛选任务书与规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "候选商家主档", f"{ENTITY} · 附件02 候选商家主档", ["商家ID", "商家名称", "类目", "区域", "年供货能力件数", "品牌类型", "候选来源", "推荐事业部", "评分冻结日"],
            [[m["id"], m["name"], m["cat"], m["region"], m["capacity"], m["brand_type"], "类目招商线索池", "母婴类目运营", SCORE_FREEZE_DATE] for m in CANDIDATES],
            [11, 28, 18, 10, 16, 16, 20, 16, 14], {5: INT, 9: "yyyy-mm-dd"},
            ["候选主档只提供池内商家身份、类目和规模输入，不包含筛选结论。"])
sheet_table(wb, "类目分布说明", f"{ENTITY} · 候选池类目分布说明", ["类目", "候选家数", "类目角色", "说明"], [
    [cat, 5, role, note] for cat, role, note in [
        ("纸尿裤/拉拉裤", "核心补缺口类目", "高频刚需，需保障稳定供给"),
        ("奶粉/辅食", "高信任门槛类目", "食品安全与品牌授权要求高"),
        ("喂养用品", "标品扩容类目", "价格力与履约稳定性重要"),
        ("洗护护肤", "成分敏感类目", "品牌力和服务能力要求高"),
        ("玩具/早教", "增长机会类目", "内容创新与价格力并重"),
        ("孕产/出行", "高客单类目", "名额少，需严格排序"),
    ]
], [18, 12, 24, 70])
wb.save(os.path.join(ATT, "附件02_候选商家主档.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
veto_rows = []
for m in CANDIDATES:
    triggered = m["veto"] == 1
    veto_rows.append([
        m["id"], m["name"], m["cat"], m["fake"], m["fake_evidence"], m["forgery"], m["forgery_evidence"],
        m["blacklist"], m["blacklist_evidence"], "确认触发" if triggered else "未触发", m["evidence_note"], SCORE_FREEZE_DATE
    ])
sheet_table(wb, "一票否决证据台账", f"{ENTITY} · 附件03 一票否决证据台账", ["商家ID", "商家名称", "类目", "售假前科标记", "售假证据编号", "资质造假标记", "资质证据编号", "黑名单关联标记", "黑名单证据编号", "证据状态", "核验说明", "证据截止日"],
            veto_rows, [11, 28, 18, 14, 18, 14, 18, 16, 18, 12, 66, 14], {4: INT, 6: INT, 8: INT, 12: "yyyy-mm-dd"},
            ["标记=1表示对应否决证据已确证；标记=0表示截至评分冻结日未见确证。该表是输入证据，不输出筛选名单。"])
sheet_table(wb, "否决规则字典", f"{ENTITY} · 一票否决规则字典", ["规则项", "触发口径", "证据要求", "处置"], [
    ["售假前科", "36个月内有平台或监管确认的售假、售伪、假货清退记录", "处罚单、平台治理记录或监管公示", "直接淘汰"],
    ["资质造假", "营业执照、商标授权、检测报告、生产许可等关键材料存在伪造或变造", "第三方核验或发证机构回函", "直接淘汰"],
    ["黑名单关联", "法定代表人、控股股东、收付款账户、实控地址与黑名单主体存在直接关联", "黑名单主档、股权穿透、账户或地址证据", "直接淘汰"],
    ["未确证线索", "只有匿名投诉、待核验舆情或弱相似信息", "不足以形成确证链", "不否决，进入观察"],
], [18, 66, 48, 22])
wb.save(os.path.join(ATT, "附件03_一票否决证据台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
def brand_evidence(score, brand_type):
    return f"{brand_type}；品牌搜索/复购/授权证据评分{score}分"
def supply_evidence(score, capacity):
    return f"年供货能力{capacity:,}件；履约稳定与产能证据评分{score}分"
def price_evidence(score):
    return f"供货价指数、促销让利与成本透明证据评分{score}分"
def service_evidence(score):
    return f"发货时效、售后响应、退换处理证据评分{score}分"
def coop_evidence(score):
    return f"联合营销、数据共享、账期配合与排期响应评分{score}分"
score_rows = []
for m in CANDIDATES:
    score_rows.append([m["id"], m["name"], m["cat"], m["brand"], brand_evidence(m["brand"], m["brand_type"]),
                       m["supply"], supply_evidence(m["supply"], m["capacity"]), m["price"], price_evidence(m["price"]),
                       m["service"], service_evidence(m["service"]), m["cooperation"], coop_evidence(m["cooperation"]), SCORE_FREEZE_DATE])
sheet_table(wb, "五维评分证据", f"{ENTITY} · 附件04 五维评分证据明细", ["商家ID", "商家名称", "类目", "品牌力得分", "品牌力证据摘要", "供给能力得分", "供给证据摘要", "价格力得分", "价格力证据摘要", "服务能力得分", "服务证据摘要", "配合度得分", "配合度证据摘要", "评分冻结日"],
            score_rows, [11, 28, 18, 12, 48, 14, 48, 12, 42, 12, 42, 12, 48, 14], {4: INT, 6: INT, 8: INT, 10: INT, 12: INT, 14: "yyyy-mm-dd"},
            ["五个维度均为0-100分输入分；加权规则见附件05。附件04不输出加权总分或名单结论。"])
sheet_table(wb, "评分维度字典", f"{ENTITY} · 五维评分维度字典", ["维度", "评分含义", "证据示例"], [
    ["品牌力", "品牌资产、授权确定性、消费者信任与类目声量", "商标/授权链、搜索指数、复购、差评治理"],
    ["供给能力", "产能、库存深度、履约稳定和扩产弹性", "产能证明、仓库/工厂审核、历史履约"],
    ["价格力", "供货价竞争力、促销让利空间和成本透明度", "报价单、成本拆解、价格带对标"],
    ["服务能力", "发货、售后、退换、客服响应与逆向物流", "SLA记录、售后工单、服务承诺"],
    ["配合度", "联合营销、数据共享、账期接受度和排期响应", "BD访谈纪要、意向书、资源承诺"],
], [16, 66, 68])
wb.save(os.path.join(ATT, "附件04_五维评分证据明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "缺口与名额参数", f"{ENTITY} · 附件05 类目供给缺口与名额参数", ["类目", "供给缺口件数", "缺口等级", "每类递补席位", "缺口结论来源", "参数说明"],
            [[cat, CATS[cat]["gap"], CATS[cat]["grade"], CATS[cat]["replacement"], "上轮招商供给缺口分析", "目标名单总席位按缺口占比分配"] for cat in CAT_ORDER],
            [18, 16, 16, 14, 30, 54], {2: INT, 4: INT},
            ["本表只提供缺口与规则参数，不列示分配后名额或筛选结果。"])
sheet_table(wb, "评分与排序参数", f"{ENTITY} · 评分、名额和排序参数", ["参数", "取值", "口径说明"], [
    ["目标名单总席位", TARGET_SEATS, "本轮招商目标商家总席位"],
    ["合格线", float(PASSLINE), "加权总分≥80.00且无一票否决"],
    ["品牌力权重", float(WEIGHTS["brand"]), "25%"],
    ["供给能力权重", float(WEIGHTS["supply"]), "25%"],
    ["价格力权重", float(WEIGHTS["price"]), "20%"],
    ["服务能力权重", float(WEIGHTS["service"]), "20%"],
    ["配合度权重", float(WEIGHTS["cooperation"]), "10%"],
    ["排序规则", "总分降序；同分比较服务能力、供给能力、商家序号", "同分不得随机处理"],
    ["递补规则", "每类名额后1名为递补；不跨类目自动挪用", "激活前重跑否决核验"],
], [24, 34, 82], {2: NUM2, 3: PCT6, 4: PCT6, 5: PCT6, 6: PCT6, 7: PCT6})
sheet_table(wb, "缺口等级解释", f"{ENTITY} · 缺口等级解释", ["缺口等级", "招商含义", "名额分配原则"], [
    ["P0紧急缺口", "供给缺口已经对类目成交形成直接约束", "优先保障目标席位"],
    ["P1重点缺口", "缺口明确且需要在本轮招商中重点补齐", "按缺口占比分配"],
    ["P2关注缺口", "缺口存在但可通过精选商家结构性补充", "保留基础席位和递补"],
], [18, 62, 62])
wb.save(os.path.join(ATT, "附件05_供给缺口与名额参数.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "筛选总览"
ws.cell(1, 1, f"{ENTITY} · 目标招商名单筛选与递补机制报告").font = TF
ws.merge_cells("A1:F1")
put(ws, 3, 1, "筛选基准日", bold=True); put(ws, 3, 2, ANALYSIS_DATE, fmt="yyyy-mm-dd")
put(ws, 4, 1, "评分冻结日", bold=True); put(ws, 4, 2, SCORE_FREEZE_DATE, fmt="yyyy-mm-dd")
put(ws, 5, 1, "任务边界", bold=True); put(ws, 5, 2, "目标名单筛选，不替代入驻审批与签约核验")
put(ws, 6, 1, "能力说明", bold=True); put(ws, 6, 2, "平台能力选项数量/顺序以领取时为准")
for j, h in enumerate(["指标", "数值", "单位/格式", "口径", "来源", "校验"], 1):
    put(ws, 8, j, h, bold=True, fill=HDR)
overview_rows = [
    (9, "候选商家数", ("=COUNTA('候选商评分测算'!$A$4:$A$33)", CANDIDATE_TOTAL), INT, "家", "附件02候选主档", "闭合"),
    (10, "覆盖类目数", ("=COUNTA('类目名额分配'!$A$4:$A$9)", len(CAT_ORDER)), INT, "个", "附件05缺口参数", "闭合"),
    (11, "目标名单总席位", ("='分析说明'!$B$16", TARGET_SEATS), INT, "个", "附件05参数", "输入"),
    (12, "分配名额合计", ("=SUM('类目名额分配'!$E$4:$E$9)", TARGET_SEATS), INT, "个", "缺口占比分配", "闭合"),
    (13, "递补席位合计", ("=SUM('类目名额分配'!$F$4:$F$9)", ALTERNATE_CNT), INT, "个", "每类1个", "闭合"),
    (14, "一票否决商家", ("=COUNTIF('候选商评分测算'!$M$4:$M$33,1)", VETO_CNT), INT, "家", "附件03确证证据", "否决"),
    (15, "合格候选数", ("=COUNTIF('候选商评分测算'!$O$4:$O$33,1)", ELIGIBLE_CNT), INT, "家", "无否决且总分≥80", "评分"),
    (16, "入选商家数", ("=COUNTIF('候选商评分测算'!$S$4:$S$33,\"入选\")", SELECTED_CNT), INT, "家", "类目名额内", "名单"),
    (17, "递补商家数", ("=COUNTIF('候选商评分测算'!$S$4:$S$33,\"递补\")", ALTERNATE_CNT), INT, "家", "名额后1位", "名单"),
    (18, "淘汰商家数", ("=COUNTIF('候选商评分测算'!$S$4:$S$33,\"淘汰\")", ELIMINATED_CNT), INT, "家", "否决/低分/名额外", "名单"),
    (19, "计数闭合差", ("=B16+B17+B18-B9", 0), INT, "家", "入选+递补+淘汰-候选总数", "必须为0"),
    (20, "一票否决淘汰", ("=COUNTIF('候选商评分测算'!$T$4:$T$33,\"一票否决\")", REASON_CNT["一票否决"]), INT, "家", "否决优先", "原因"),
    (21, "低于合格线淘汰", ("=COUNTIF('候选商评分测算'!$T$4:$T$33,\"低于合格线\")", REASON_CNT["低于合格线"]), INT, "家", "总分<80", "原因"),
    (22, "名额外淘汰", ("=COUNTIF('候选商评分测算'!$T$4:$T$33,\"名额外淘汰\")", REASON_CNT["名额外淘汰"]), INT, "家", "合格但无席位", "原因"),
    (23, "淘汰原因闭合差", ("=B20+B21+B22-B18", 0), INT, "家", "三类淘汰原因合计-淘汰数", "必须为0"),
    (24, "入选率", ("=B16/B9", float(rate(SELECTED_CNT, CANDIDATE_TOTAL))), PCT6, "%", "入选/候选", "比例"),
    (25, "递补覆盖率", ("=B17/B13", float(rate(ALTERNATE_CNT, ALTERNATE_CNT))), PCT6, "%", "递补/递补席位", "比例"),
    (26, "候选平均分", ("=AVERAGE('候选商评分测算'!$L$4:$L$33)", SCORE_AVG_FLOAT), NUM2, "分", "30家候选加权总分均值", "评分"),
    (27, "入选总分合计", ("=SUMIF('候选商评分测算'!$S$4:$S$33,\"入选\",'候选商评分测算'!$L$4:$L$33)", float(SELECTED_SCORE_SUM)), NUM2, "分", "入选商家总分合计", "评分"),
    (28, "递补总分合计", ("=SUMIF('候选商评分测算'!$S$4:$S$33,\"递补\",'候选商评分测算'!$L$4:$L$33)", float(ALTERNATE_SCORE_SUM)), NUM2, "分", "递补商家总分合计", "评分"),
]
for row, label, val, fmt, unit, basis, check in overview_rows:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt); put(ws, row, 3, unit); put(ws, row, 4, basis); put(ws, row, 5, "交付物公式复算"); put(ws, row, 6, check)
put(ws, 31, 1, "管理结论", bold=True); ws.merge_cells("A31:F31")
conclusions = [
    f"候选池{CANDIDATE_TOTAL}家，合格候选{ELIGIBLE_CNT}家；目标名单{SELECTED_CNT}家、递补{ALTERNATE_CNT}家、淘汰{ELIMINATED_CNT}家，计数闭合差0。",
    f"一票否决{VETO_CNT}家，其中NB-05售假前科、SK-05资质造假、FD-05黑名单关联；否决优先于加权总分。",
    "奶粉/辅食出现86.50分同分名额边界：MF-02因服务能力90分高于MF-03的85分而入选，MF-03进入递补队列。",
]
for i, text in enumerate(conclusions, 32):
    put(ws, i, 1, text); ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
autowidth(ws, [26, 18, 14, 34, 26, 14]); wrap_all(ws, 1)

# Central scoring sheet.
ws = wb.create_sheet("候选商评分测算")
headers = ["商家ID", "商家名称", "类目", "品牌力", "供给能力", "价格力", "服务能力", "配合度", "售假前科", "资质造假", "黑名单关联", "加权总分", "一票否决", "否决原因", "合格标记", "类目名额", "递补席位", "类目内排名", "筛选结果", "结果原因", "边界标记", "年供货能力", "区域", "品牌类型", "商家序号"]
ws.cell(1, 1, f"{ENTITY} · 候选商家一票否决与五维加权评分测算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
cat_rows = {cat: [4 + i for i, m in enumerate(CANDIDATES) if m["cat"] == cat] for cat in CAT_ORDER}
def make_rank_formula(row, cat):
    terms = []
    for other in cat_rows[cat]:
        if other == row:
            continue
        better = (f'OR($L${other}>$L{row},'
                  f'AND($L${other}=$L{row},$G${other}>$G{row}),'
                  f'AND($L${other}=$L{row},$G${other}=$G{row},$E${other}>$E{row}),'
                  f'AND($L${other}=$L{row},$G${other}=$G{row},$E${other}=$E{row},$Y${other}<$Y{row}))')
        terms.append(f'IF(AND($C${other}=$C{row},$O${other}=1,{better}),1,0)')
    return f'=IF(O{row}=0,99,1+' + '+'.join(terms) + ')'
for idx, m in enumerate(CANDIDATES):
    row = idx + 4; src = 35 + idx
    catlit = m["cat"]; scorelit = declit(m["score"])
    tiecount = f'COUNTIFS($C$4:$C$33,"{catlit}",$L$4:$L$33,{scorelit},$O$4:$O$33,1)'
    vals = [
        (f"='分析说明'!A{src}", m["id"]),
        (f"='分析说明'!B{src}", m["name"]),
        (f"='分析说明'!C{src}", m["cat"]),
        (f"='分析说明'!D{src}", m["brand"]),
        (f"='分析说明'!E{src}", m["supply"]),
        (f"='分析说明'!F{src}", m["price"]),
        (f"='分析说明'!G{src}", m["service"]),
        (f"='分析说明'!H{src}", m["cooperation"]),
        (f"='分析说明'!I{src}", m["fake"]),
        (f"='分析说明'!J{src}", m["forgery"]),
        (f"='分析说明'!K{src}", m["blacklist"]),
        (f"=ROUND(D{row}*0.25+E{row}*0.25+F{row}*0.2+G{row}*0.2+H{row}*0.1,2)", float(m["score"])),
        (f"=IF(OR(I{row}=1,J{row}=1,K{row}=1),1,0)", m["veto"]),
        (f'=IF(I{row}=1,"售假前科",IF(J{row}=1,"资质造假",IF(K{row}=1,"黑名单关联","无")))', m["veto_reason"]),
        (f"=IF(AND(M{row}=0,L{row}>=80),1,0)", m["eligible"]),
        (f"=VLOOKUP(C{row},'类目名额分配'!$A$4:$F$9,5,FALSE)", m["quota"]),
        (f"=VLOOKUP(C{row},'类目名额分配'!$A$4:$F$9,6,FALSE)", m["replacement"]),
        (make_rank_formula(row, m["cat"]), m["rank"]),
        (f'=IF(M{row}=1,"淘汰",IF(O{row}=0,"淘汰",IF(R{row}<=P{row},"入选",IF(R{row}<=P{row}+Q{row},"递补","淘汰"))))', m["result"]),
        (f'=IF(M{row}=1,"一票否决",IF(L{row}<80,"低于合格线",IF(R{row}<=P{row},"类目名额内",IF(R{row}<=P{row}+Q{row},"递补队列","名额外淘汰"))))', m["reason"]),
        (f'=IF(AND({tiecount}>1,O{row}=1,R{row}>=P{row},R{row}<=P{row}+Q{row}),"同分名额边界",IF(AND(M{row}=0,L{row}=80),"恰压线合格",IF(AND(M{row}=0,L{row}<80,L{row}>=79.95),"临界未达标",IF(AND(M{row}=1,L{row}>=84),"高分否决判例",IF(AND(O{row}=1,R{row}=P{row}),"名额末位",IF(AND(O{row}=1,R{row}=P{row}+Q{row}),"递补末位",""))))))', m["boundary"]),
        (f"='分析说明'!L{src}", m["capacity"]),
        (f"='分析说明'!M{src}", m["region"]),
        (f"='分析说明'!N{src}", m["brand_type"]),
        (f"='分析说明'!O{src}", m["seq"]),
    ]
    fmts = {4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: NUM2, 13: INT, 15: INT, 16: INT, 17: INT, 18: INT, 22: INT, 25: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 35, 1, "合计/计数", bold=True)
for col, val, fmt in [(12, float(SCORE_TOTAL), NUM2), (13, VETO_CNT, INT), (15, ELIGIBLE_CNT, INT)]:
    L = get_column_letter(col)
    put(ws, 35, col, (f"=SUM({L}4:{L}33)", val), fmt=fmt, bold=True)
for col, label, val in [(18, "入选", SELECTED_CNT), (19, "递补", ALTERNATE_CNT), (20, "淘汰", ELIMINATED_CNT)]:
    if col == 18:
        formula = f"=COUNTIF($S$4:$S$33,\"{label}\")"
    elif col == 19:
        formula = f"=COUNTIF($S$4:$S$33,\"{label}\")"
    else:
        formula = f"=COUNTIF($S$4:$S$33,\"{label}\")"
    put(ws, 35, col, (formula, val), fmt=INT, bold=True)
autowidth(ws, [11, 28, 18, 10, 10, 10, 10, 10, 10, 10, 12, 11, 10, 14, 10, 10, 10, 11, 10, 14, 16, 14, 10, 16, 10])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Category allocation sheet.
ws = wb.create_sheet("类目名额分配")
ch = ["类目", "供给缺口件数", "缺口占比", "原始名额", "分配名额", "递补席位", "候选数", "合格数", "入选数", "递补数", "淘汰数", "计数闭合差", "名额使用差", "递补填充差", "合格未获席位", "类目处置建议"]
ws.cell(1, 1, f"{ENTITY} · 类目名额分配与结果闭合").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
CAT_ACTION = {
    "纸尿裤/拉拉裤": "P0缺口优先保障3席，递补商家随时激活",
    "奶粉/辅食": "同分末位按服务能力裁决，递补商家保持证据有效",
    "喂养用品": "压线候选进入递补，低分和黑名单关联不得补位",
    "洗护护肤": "资质造假否决，合格未获席位商家进入观察池",
    "玩具/早教": "保持2席目标名单，低分候选不进入递补",
    "孕产/出行": "仅1个正式席位，递补顺位严格锁定",
}
for ridx, cat in enumerate(CAT_ORDER, 4):
    st = CATS[cat]; src = 26 + CAT_ORDER.index(cat)
    vals = [
        (f"='分析说明'!A{src}", cat),
        (f"='分析说明'!B{src}", st["gap"]),
        (f"=B{ridx}/SUM($B$4:$B$9)", float(st["share"])),
        (f"=C{ridx}*'分析说明'!$B$16", float(st["raw_seats"])),
        (f"=ROUND(D{ridx},0)", st["quota"]),
        (f"='分析说明'!D{src}", st["replacement"]),
        (f"=COUNTIFS('候选商评分测算'!$C$4:$C$33,\"{cat}\")", st["candidates"]),
        (f"=COUNTIFS('候选商评分测算'!$C$4:$C$33,\"{cat}\",'候选商评分测算'!$O$4:$O$33,1)", st["eligible"]),
        (f"=COUNTIFS('候选商评分测算'!$C$4:$C$33,\"{cat}\",'候选商评分测算'!$S$4:$S$33,\"入选\")", st["selected"]),
        (f"=COUNTIFS('候选商评分测算'!$C$4:$C$33,\"{cat}\",'候选商评分测算'!$S$4:$S$33,\"递补\")", st["alternate"]),
        (f"=COUNTIFS('候选商评分测算'!$C$4:$C$33,\"{cat}\",'候选商评分测算'!$S$4:$S$33,\"淘汰\")", st["eliminated"]),
        (f"=I{ridx}+J{ridx}+K{ridx}-G{ridx}", 0),
        (f"=I{ridx}-E{ridx}", 0),
        (f"=J{ridx}-F{ridx}", 0),
        (f"=H{ridx}-I{ridx}-J{ridx}", st["eligible_unallocated"]),
        CAT_ACTION[cat],
    ]
    fmts = {2: INT, 3: PCT6, 4: NUM2, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: INT, 14: INT, 15: INT}
    for j, v in enumerate(vals, 1):
        put(ws, ridx, j, v, fmt=fmts.get(j))
put(ws, 11, 1, "合计", bold=True)
for col, val in [(2, TOTAL_GAP), (5, TARGET_SEATS), (6, ALTERNATE_CNT), (7, CANDIDATE_TOTAL), (8, ELIGIBLE_CNT), (9, SELECTED_CNT), (10, ALTERNATE_CNT), (11, ELIMINATED_CNT), (12, 0), (13, 0), (14, 0), (15, REASON_CNT["名额外淘汰"])]:
    L = get_column_letter(col)
    put(ws, 11, col, (f"=SUM({L}4:{L}9)", val), fmt=INT, bold=True)
put(ws, 11, 3, ("=B11/SUM($B$4:$B$9)", 1.0), fmt=PCT6, bold=True)
put(ws, 11, 4, ("=SUM(D4:D9)", float(sum(st["raw_seats"] for st in CATS.values()))), fmt=NUM2, bold=True)
autowidth(ws, [18, 15, 13, 12, 11, 11, 10, 10, 10, 10, 10, 12, 12, 12, 14, 58])
wrap_all(ws, 1)

# Target list and alternate sheet.
ws = wb.create_sheet("目标名单与递补")
lh = ["名单类型", "类目", "类目内排名", "商家ID", "商家名称", "加权总分", "品牌力", "供给能力", "价格力", "服务能力", "配合度", "结果原因", "边界标记", "名单说明"]
ws.cell(1, 1, f"{ENTITY} · 目标招商名单与递补队列").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lh))
for j, h in enumerate(lh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for outrow, m in enumerate(LIST_ROWS, 4):
    src = 4 + CANDIDATES.index(m)
    note = f"{m['cat']}正式名额第{m['rank']}位" if m["result"] == "入选" else f"{m['cat']}递补第{m['rank']-m['quota']}顺位"
    vals = [
        (f"='候选商评分测算'!S{src}", m["result"]),
        (f"='候选商评分测算'!C{src}", m["cat"]),
        (f"='候选商评分测算'!R{src}", m["rank"]),
        (f"='候选商评分测算'!A{src}", m["id"]),
        (f"='候选商评分测算'!B{src}", m["name"]),
        (f"='候选商评分测算'!L{src}", float(m["score"])),
        (f"='候选商评分测算'!D{src}", m["brand"]),
        (f"='候选商评分测算'!E{src}", m["supply"]),
        (f"='候选商评分测算'!F{src}", m["price"]),
        (f"='候选商评分测算'!G{src}", m["service"]),
        (f"='候选商评分测算'!H{src}", m["cooperation"]),
        (f"='候选商评分测算'!T{src}", m["reason"]),
        (f"='候选商评分测算'!U{src}", m["boundary"]),
        note,
    ]
    fmts = {3: INT, 6: NUM2, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT}
    for j, v in enumerate(vals, 1):
        put(ws, outrow, j, v, fmt=fmts.get(j))
put(ws, 23, 1, "入选计数", bold=True); put(ws, 23, 2, ("=COUNTIF($A$4:$A$21,\"入选\")", SELECTED_CNT), fmt=INT)
put(ws, 24, 1, "递补计数", bold=True); put(ws, 24, 2, ("=COUNTIF($A$4:$A$21,\"递补\")", ALTERNATE_CNT), fmt=INT)
put(ws, 25, 1, "名单闭合差", bold=True); put(ws, 25, 2, ("=B23+B24-COUNTA($A$4:$A$21)", 0), fmt=INT)
put(ws, 27, 1, "排序规则", bold=True); put(ws, 27, 2, "加权总分降序；同分依次比较服务能力、供给能力、商家序号升序"); ws.merge_cells("B27:N27")
autowidth(ws, [12, 18, 12, 11, 30, 11, 10, 10, 10, 10, 10, 14, 16, 34])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Replacement mechanism sheet.
ws = wb.create_sheet("递补机制设计")
ws.cell(1, 1, f"{ENTITY} · 递补机制设计与待命队列").font = TF
ws.merge_cells("A1:I1")
mechanism_rules = [
    ("触发条件", "入选者放弃、5个工作日未确认、新增一票否决证据、资质复核失败、主动退出或类目名额扩容"),
    ("激活顺序", "只在同类目递补队列内按顺位激活；队列空缺时不跨类目自动挪用，须重新走缺口评审"),
    ("确认时限", "递补激活通知后3个工作日内确认合作意向；逾期视为放弃并顺延"),
    ("激活前复核", "重跑售假前科、资质造假、黑名单关联核验；核验评分证据仍在30天有效期内"),
    ("名单冻结", "目标名单和递补队列以本次交付物为准；任何人工调整必须保留审批记录"),
    ("退出机制", "递补商家被激活后原队列关闭；未激活递补商家保留观察资格90天"),
]
for j, h in enumerate(["机制项", "设计要求"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, (a, b) in enumerate(mechanism_rules, 4):
    put(ws, row, 1, a); put(ws, row, 2, b); ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
ws.cell(11, 1, "递补待命队列").font = TF; ws.merge_cells("A11:I11")
qh = ["类目", "递补顺位", "商家ID", "商家名称", "加权总分", "当前状态", "激活触发", "复核要求", "预期动作"]
for j, h in enumerate(qh, 1):
    put(ws, 12, j, h, bold=True, fill=HDR)
for outrow, m in enumerate(ALTERNATES, 13):
    src = 4 + CANDIDATES.index(m)
    vals = [
        (f"='候选商评分测算'!C{src}", m["cat"]),
        (f"='候选商评分测算'!R{src}-'候选商评分测算'!P{src}", m["rank"] - m["quota"]),
        (f"='候选商评分测算'!A{src}", m["id"]),
        (f"='候选商评分测算'!B{src}", m["name"]),
        (f"='候选商评分测算'!L{src}", float(m["score"])),
        (f"='候选商评分测算'!S{src}", m["result"]),
        "入选者退出/逾期未确认/新增否决/名额扩容",
        "激活前重跑一票否决并校验评分有效期",
        "待命，不主动触达正式签约流程",
    ]
    for j, v in enumerate(vals, 1):
        put(ws, outrow, j, v, fmt=INT if j == 2 else NUM2 if j == 5 else None)
put(ws, 21, 1, "待命队列闭合", bold=True)
put(ws, 21, 2, ("=COUNTIF($F$13:$F$18,\"递补\")", ALTERNATE_CNT), fmt=INT)
put(ws, 21, 3, ("=B21-SUM('类目名额分配'!$F$4:$F$9)", 0), fmt=INT)
autowidth(ws, [18, 11, 11, 30, 11, 12, 46, 44, 34])
wrap_all(ws, 1)

# Boundary validation sheet.
ws = wb.create_sheet("边界判例核验")
bh = ["判例类型", "商家ID", "类目", "关键实际值", "关键预期值", "结果实际", "结果预期", "核验结果", "说明"]
ws.cell(1, 1, f"{ENTITY} · 筛选边界判例核验").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bh))
for j, h in enumerate(bh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
def midrow(mid):
    return 4 + next(i for i, m in enumerate(CANDIDATES) if m["id"] == mid)
case_specs = [
    ("恰压线合格", "FD-03", "score", 80.00, "递补", "80.00按阈值下沿含判为合格，并因类目内第3位进入递补"),
    ("同分入选裁决", "MF-02", "service", 90, "入选", "总分同为86.50，MF-02服务能力90分高于MF-03"),
    ("同分递补裁决", "MF-03", "service", 85, "递补", "总分同为86.50，MF-03服务能力85分，进入递补"),
    ("售假高分否决", "NB-05", "score", 93.00, "淘汰", "93.00分仍因售假前科一票否决"),
    ("黑名单关联否决", "FD-05", "score", 85.00, "淘汰", "85.00分仍因黑名单关联一票否决"),
    ("资质造假否决", "SK-05", "score", 84.00, "淘汰", "84.00分仍因资质造假一票否决"),
    ("临界未达标", "FD-04", "score", 79.95, "淘汰", "低于80.00合格线0.05分，不得入递补"),
    ("低分淘汰", "TY-04", "score", 78.00, "淘汰", "低于合格线且无豁免"),
    ("合格名额外", "MAT-03", "score", 86.00, "淘汰", "合格但孕产/出行仅1席且未进入递补顺位"),
    ("递补末位锁定", "MAT-02", "score", 87.00, "递补", "孕产/出行唯一递补席位，激活顺序固定"),
]
for row, (label, mid, keytype, keyexp, resultexp, note) in enumerate(case_specs, 4):
    m = next(x for x in CANDIDATES if x["id"] == mid); src = midrow(mid)
    key_formula = f"='候选商评分测算'!G{src}" if keytype == "service" else f"='候选商评分测算'!L{src}"
    key_actual = m["service"] if keytype == "service" else float(m["score"])
    vals = [label, (f"='候选商评分测算'!A{src}", mid), (f"='候选商评分测算'!C{src}", m["cat"]),
            (key_formula, key_actual), keyexp, (f"='候选商评分测算'!S{src}", m["result"]), resultexp,
            (f'=IF(AND(D{row}=E{row},F{row}=G{row}),"通过","失败")', "通过"), note]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (4, 5) and keytype == "score" else INT if j in (4, 5) else None)
put(ws, 16, 1, "判例闭合", bold=True)
put(ws, 16, 2, ("=COUNTIF($H$4:$H$13,\"通过\")", len(case_specs)), fmt=INT)
put(ws, 16, 3, ("=COUNTA($A$4:$A$13)", len(case_specs)), fmt=INT)
put(ws, 16, 4, ("=IF(B16=C16,\"通过\",\"失败\")", "通过"))
autowidth(ws, [18, 11, 18, 13, 13, 12, 12, 12, 66])
wrap_all(ws, 1)

# Reconciliation sheet.
ws = wb.create_sheet("勾稽校验")
ws.cell(1, 1, f"{ENTITY} · 候选、名额、结果与判例勾稽校验").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
    ("候选主档闭合", "=COUNTA('候选商评分测算'!$A$4:$A$33)", CANDIDATE_TOTAL, "=COUNTA('分析说明'!$A$35:$A$64)", CANDIDATE_TOTAL, "测算表=候选输入快照"),
    ("类目输入闭合", "=COUNTA('类目名额分配'!$A$4:$A$9)", len(CAT_ORDER), "=COUNTA('分析说明'!$A$26:$A$31)", len(CAT_ORDER), "6个类目"),
    ("名额分配闭合", "=SUM('类目名额分配'!$E$4:$E$9)", TARGET_SEATS, "='分析说明'!$B$16", TARGET_SEATS, "类目名额合计=目标总席位"),
    ("递补席位闭合", "=SUM('类目名额分配'!$F$4:$F$9)", ALTERNATE_CNT, "=COUNTIF('候选商评分测算'!$S$4:$S$33,\"递补\")", ALTERNATE_CNT, "每类1席且全部形成队列"),
    ("名单计数闭合", "=COUNTIF('候选商评分测算'!$S$4:$S$33,\"入选\")+COUNTIF('候选商评分测算'!$S$4:$S$33,\"递补\")+COUNTIF('候选商评分测算'!$S$4:$S$33,\"淘汰\")", CANDIDATE_TOTAL, "=COUNTA('候选商评分测算'!$A$4:$A$33)", CANDIDATE_TOTAL, "入选+递补+淘汰=候选总数"),
    ("入选名额闭合", "=COUNTIF('候选商评分测算'!$S$4:$S$33,\"入选\")", SELECTED_CNT, "=SUM('类目名额分配'!$E$4:$E$9)", TARGET_SEATS, "入选数=分配名额合计"),
    ("淘汰原因闭合", "=COUNTIF('候选商评分测算'!$T$4:$T$33,\"一票否决\")+COUNTIF('候选商评分测算'!$T$4:$T$33,\"低于合格线\")+COUNTIF('候选商评分测算'!$T$4:$T$33,\"名额外淘汰\")", ELIMINATED_CNT, "=COUNTIF('候选商评分测算'!$S$4:$S$33,\"淘汰\")", ELIMINATED_CNT, "三类淘汰原因互斥"),
    ("否决标记闭合", "=COUNTIF('候选商评分测算'!$M$4:$M$33,1)+COUNTIF('候选商评分测算'!$M$4:$M$33,0)", CANDIDATE_TOTAL, "=COUNTA('候选商评分测算'!$A$4:$A$33)", CANDIDATE_TOTAL, "每个候选必须有0/1否决标记"),
    ("合格标记闭合", "=COUNTIF('候选商评分测算'!$O$4:$O$33,1)+COUNTIF('候选商评分测算'!$O$4:$O$33,0)", CANDIDATE_TOTAL, "=COUNTA('候选商评分测算'!$A$4:$A$33)", CANDIDATE_TOTAL, "每个候选必须有0/1合格标记"),
    ("类目计数闭合", "=SUM('类目名额分配'!$L$4:$L$9)", 0, "=0", 0, "各类目入选+递补+淘汰-候选数合计差"),
    ("名额使用闭合", "=SUM('类目名额分配'!$M$4:$M$9)", 0, "=0", 0, "各类目入选数-分配名额合计差"),
    ("递补填充闭合", "=SUM('类目名额分配'!$N$4:$N$9)", 0, "=0", 0, "各类目递补数-递补席位合计差"),
    ("边界判例闭合", "=COUNTIF('边界判例核验'!$H$4:$H$13,\"通过\")", len(case_specs), "=COUNTA('边界判例核验'!$A$4:$A$13)", len(case_specs), "10条判例全部通过"),
    ("加权总分闭合", "=SUM('候选商评分测算'!$L$4:$L$33)", float(SCORE_TOTAL), "=" + str(float(SCORE_TOTAL)), float(SCORE_TOTAL), "30家候选加权总分合计"),
    ("同分边界核验", "=ABS('候选商评分测算'!L10-'候选商评分测算'!L11)", 0, "=0", 0, "MF-02与MF-03总分差为0"),
    ("递补队列闭合", "=COUNTIF('目标名单与递补'!$A$4:$A$21,\"递补\")", ALTERNATE_CNT, "=SUM('类目名额分配'!$F$4:$F$9)", ALTERNATE_CNT, "名单表递补=类目递补席位"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2 if isinstance(lv, float) and not float(lv).is_integer() else INT)
    put(ws, row, 3, (rf, rv), fmt=NUM2 if isinstance(rv, float) and not float(rv).is_integer() else INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},6)", 0), fmt=INT)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.000001,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [28, 22, 22, 12, 12, 62])
wrap_all(ws, 1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws = wb.create_sheet("分析说明")
ws.cell(1, 1, f"{ENTITY} · 规则、参数与源数据快照").font = TF
ws.merge_cells("A1:Q1")
for j, h in enumerate(["规则", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("候选池", "30家候选商家分属6个母婴类目；商家ID唯一，不跨类目重复"),
    ("一票否决", "售假前科、资质造假、黑名单关联任一确证即淘汰；否决优先于分数"),
    ("五维权重", "品牌力25%、供给能力25%、价格力20%、服务能力20%、配合度10%；总分保留2位"),
    ("合格线", "加权总分≥80.00且无一票否决；80.00为下沿含，79.95为临界未达标"),
    ("类目名额", "目标名单总席位12个，按类目供给缺口占比分配并四舍五入取整"),
    ("排序", "总分降序；同分依次比较服务能力、供给能力、商家序号升序"),
    ("递补", "每类正式名额后1名为递补；不跨类目自动挪用；激活前重跑否决核验"),
    ("精度", "百分比6位小数；评分用Decimal+ROUND_HALF_UP；公式缓存回读零误差"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4):
    put(ws, row, 1, a); put(ws, row, 2, b)
ws.cell(14, 1, "筛选参数快照（附件05只读镜像）").font = TF; ws.merge_cells("A14:C14")
for j, h in enumerate(["参数", "值", "说明"], 1):
    put(ws, 15, j, h, bold=True, fill=HDR)
param_rows = [
    ("目标名单总席位", TARGET_SEATS, "本轮招商目标商家总席位"),
    ("合格线", float(PASSLINE), "加权总分≥80.00"),
    ("品牌力权重", float(WEIGHTS["brand"]), "25%"),
    ("供给能力权重", float(WEIGHTS["supply"]), "25%"),
    ("价格力权重", float(WEIGHTS["price"]), "20%"),
    ("服务能力权重", float(WEIGHTS["service"]), "20%"),
    ("配合度权重", float(WEIGHTS["cooperation"]), "10%"),
]
for row, (a, b, c) in enumerate(param_rows, 16):
    put(ws, row, 1, a); put(ws, row, 2, b, fmt=INT if row == 16 else NUM2 if row == 17 else PCT6); put(ws, row, 3, c)
ws.cell(24, 1, "类目缺口输入快照（附件05只读镜像）").font = TF; ws.merge_cells("A24:F24")
for j, h in enumerate(["类目", "供给缺口件数", "缺口等级", "递补席位", "缺口结论来源", "参数说明"], 1):
    put(ws, 25, j, h, bold=True, fill=HDR)
for row, cat in enumerate(CAT_ORDER, 26):
    st = CATS[cat]
    vals = [cat, st["gap"], st["grade"], st["replacement"], "上轮招商供给缺口分析", "按缺口占比分配目标席位"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in (2, 4) else None)
ws.cell(33, 1, "候选商家输入快照（附件02/03/04只读镜像）").font = TF; ws.merge_cells("A33:Q33")
for j, h in enumerate(["商家ID", "商家名称", "类目", "品牌力", "供给能力", "价格力", "服务能力", "配合度", "售假前科", "资质造假", "黑名单关联", "年供货能力", "区域", "品牌类型", "商家序号", "证据状态", "评分冻结日"], 1):
    put(ws, 34, j, h, bold=True, fill=HDR)
for row, m in enumerate(CANDIDATES, 35):
    vals = [m["id"], m["name"], m["cat"], m["brand"], m["supply"], m["price"], m["service"], m["cooperation"],
            m["fake"], m["forgery"], m["blacklist"], m["capacity"], m["region"], m["brand_type"], m["seq"],
            "确认触发" if m["veto"] else "未触发", SCORE_FREEZE_DATE]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in tuple(list(range(4, 13)) + [15]) else "yyyy-mm-dd" if j == 17 else None)
autowidth(ws, [14, 28, 18, 10, 10, 10, 10, 10, 10, 10, 12, 14, 10, 16, 10, 12, 14])
wrap_all(ws, 1)

# Save and independent readback validation.
DELIVERABLE_NAME = "目标招商名单筛选与递补机制报告.xlsx"
path = os.path.join(DEL, DELIVERABLE_NAME)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    ok = ((got == exp) or (exp == "" and got is None)) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
assert all(wv["勾稽校验"].cell(r, 5).value == "通过" for r in range(4, 4 + len(checks)))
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
TODAY = date.today().isoformat()
fmt_int = lambda x: f"{x:,}"
selected_lines = "\n".join(
    f"- {m['cat']}第{m['rank']}位：{m['id']} {m['name']}，加权总分{float(m['score']):.2f}，边界标记={m['boundary'] or '无'}。"
    for m in SELECTED
)
alternate_lines = "\n".join(
    f"- {m['cat']}递补第{m['rank']-m['quota']}顺位：{m['id']} {m['name']}，加权总分{float(m['score']):.2f}。"
    for m in ALTERNATES
)
cat_lines = "\n".join(
    f"- {cat}：缺口{fmt_int(CATS[cat]['gap'])}件、原始名额{float(CATS[cat]['raw_seats']):.2f}、分配{CATS[cat]['quota']}席；候选{CATS[cat]['candidates']}家、合格{CATS[cat]['eligible']}家、入选{CATS[cat]['selected']}家、递补{CATS[cat]['alternate']}家、淘汰{CATS[cat]['eliminated']}家。"
    for cat in CAT_ORDER
)

skill_desc = "平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。"
roles = "招商运营专员、平台运营经理、生态运营、商家管理专员、品类运营"
ability_options = "一票否决规则执行 ||| 五维加权评分计算 ||| 类目名额分配与排序 ||| 边界案例识别 ||| 递补机制设计 [5/5]"

prompt = f"""你是{ENTITY}平台招商运营专员。以{ANALYSIS_DATE.isoformat()}为筛选基准日，需根据上轮招商供给缺口结论，从30家候选商家中筛选目标招商名单，输出《{DELIVERABLE_NAME}》，供2027年Q1类目招商触达、名额会审和递补管理使用。

现提供：附件01目标商家筛选任务书与规则；附件02候选商家主档；附件03一票否决证据台账；附件04五维评分证据明细；附件05供给缺口与名额参数。

请完成：①按附件03执行售假前科、资质造假、黑名单关联三类一票否决，否决优先于任何分数；②按“品牌力25%+供给能力25%+价格力20%+服务能力20%+配合度10%”计算加权总分，保留2位小数；③以80.00分为合格线，正确识别恰压线合格和临界未达标判例；④按类目供给缺口占比把12个目标席位分配到6个类目，分配名额合计必须等于12；⑤在同类目合格候选内按总分降序排序，同分依次比较服务能力、供给能力、商家序号升序，正确识别并裁决同分名额边界；⑥类目名额内形成入选名单，每类其后1名形成递补队列，其余淘汰；⑦设计递补触发、激活顺序、确认时限、激活前复核和名单冻结机制；⑧完成候选、名额、结果、判例的全量勾稽。

注意：本题只做目标商家名单筛选与递补机制设计，不做入驻审批、签约材料核验或合作方案制定。所有数字须可由附件01~05独立复算；入选+递补+淘汰必须等于候选总数；百分比保留6位小数；计数与勾稽差必须为0。"""

golden = f"""《{DELIVERABLE_NAME[:-5]}》目标结论
（{ENTITY} · 筛选基准日{ANALYSIS_DATE.isoformat()} · 评分冻结日{SCORE_FREEZE_DATE.isoformat()}）

一、总体筛选结论
候选池{CANDIDATE_TOTAL}家，覆盖6个母婴类目。执行一票否决和五维加权评分后，合格候选{ELIGIBLE_CNT}家；最终入选{SELECTED_CNT}家、递补{ALTERNATE_CNT}家、淘汰{ELIMINATED_CNT}家。入选率{pct6(rate(SELECTED_CNT, CANDIDATE_TOTAL))}；入选+递补+淘汰-候选总数=0。

二、一票否决执行
3家商家触发一票否决并全部淘汰：NB-05因售假前科否决（加权总分93.00分仍不得豁免），SK-05因资质造假否决（84.00分），FD-05因黑名单关联否决（85.00分）。售假前科、资质造假、黑名单关联均为确证证据触发；未确证线索不直接否决。

三、五维评分与类目名额
权重为品牌力25%、供给能力25%、价格力20%、服务能力20%、配合度10%。30家候选平均分{float(SCORE_AVG):.2f}分。目标名单总席位{TARGET_SEATS}个，按供给缺口占比分配如下：
{cat_lines}

四、目标招商名单
{selected_lines}

五、递补队列
{alternate_lines}

六、边界判例
FD-03加权总分恰为80.00，按阈值下沿含规则判为合格，并进入喂养用品递补队列。FD-04为79.95，差0.05分，判为临界未达标并淘汰。奶粉/辅食MF-02与MF-03同为86.50分且处于名额末位/递补边界，按同分规则先比较服务能力：MF-02服务能力90分，入选；MF-03服务能力85分，递补。该判例证明同分不得随机排序。MAT-03虽为86.00分合格候选，但孕产/出行仅1个正式名额且其排名未进入递补顺位，判为名额外淘汰。

七、递补机制设计
递补队列固定在同类目内使用。触发条件包括入选者放弃、5个工作日未确认、新增一票否决证据、资质复核失败、主动退出或类目名额扩容。递补激活通知后3个工作日内必须确认合作意向，逾期顺延。激活前必须重跑售假前科、资质造假、黑名单关联核验，并确认评分证据仍在30天有效期内。递补不跨类目自动挪用；类目队列空缺时须重新走缺口评审。未激活递补商家保留观察资格90天。

八、勾稽与交付
交付物须保留候选评分测算、类目名额分配、目标名单、递补机制、边界判例和勾稽校验。计数闭合为入选{SELECTED_CNT}+递补{ALTERNATE_CNT}+淘汰{ELIMINATED_CNT}=候选{CANDIDATE_TOTAL}；淘汰原因闭合为一票否决{REASON_CNT['一票否决']}+低于合格线{REASON_CNT['低于合格线']}+名额外淘汰{REASON_CNT['名额外淘汰']}=淘汰{ELIMINATED_CNT}；类目名额合计{TARGET_SEATS}，递补席位合计{ALTERNATE_CNT}，全部勾稽差为0。"""

steps = [
    "锁定筛选口径：确认30家候选、6个类目、12个目标席位、每类1个递补席位、80.00合格线、五维权重和一票否决证据截止日。",
    "执行一票否决：逐项核验售假前科、资质造假、黑名单关联确证证据，先标记否决商家，再进入评分排序。",
    "计算五维加权总分：按品牌力25%、供给能力25%、价格力20%、服务能力20%、配合度10%计算并保留2位小数，识别80.00压线与79.95临界未达标。",
    "分配类目名额：按供给缺口件数占比把12个目标席位分配到6个类目，核验分配名额合计等于12。",
    "类目内排序与裁决：只对合格候选排序，按总分、服务能力、供给能力、商家序号执行同分裁决，确定入选、递补和淘汰。",
    "设计递补机制并勾稽：固定同类目递补顺位、触发条件、确认时限和激活前复核要求，复核候选、名额、结果、原因和判例全部闭合。",
]

rubrics = [
    ["一票否决规则执行正确", "3家确证否决商家全部淘汰：NB-05售假前科、SK-05资质造假、FD-05黑名单关联；否决优先于总分，高分不得豁免", "一票否决是招商准入红线，若先按总分排序再人工剔除，会污染名额和递补顺位", "附件03一票否决证据台账、附件01 R-02、交付物候选商评分测算/边界判例核验", "否决商家3家、否决原因计数3家；NB-05为93.00分、FD-05为85.00分、SK-05为84.00分，容差±0", "允许按证据类型分列更多明细，但三类确证标记、证据编号和否决优先级不得改变", "把高分否决商家放入入选或递补、把未确证线索直接否决、漏掉任一确证证据——否决执行失败"],
    ["五维加权评分计算正确", f"30家候选均按品牌力25%+供给能力25%+价格力20%+服务能力20%+配合度10%计算，总分保留2位；候选平均分{float(SCORE_AVG):.2f}分", "五维权重体现招商筛选的品牌、供给、价格、服务和配合平衡，不能改为等权或单维排序", "附件04评分证据、附件05评分参数、交付物候选商评分测算/勾稽校验", f"30家候选总分合计{float(SCORE_TOTAL):.2f}分、平均分{float(SCORE_AVG):.2f}分；权重合计100.000000%，容差±0.01", "允许增加辅助指标展示，但五项规定维度、权重和ROUND_HALF_UP口径不得改变", "漏乘权重、五维简单平均、保留位数错误、用人工主观分替代附件04输入分——评分失败"],
    ["类目名额分配正确", "12个目标席位按供给缺口占比分配为纸尿裤/拉拉裤3、奶粉/辅食2、喂养用品2、洗护护肤2、玩具/早教2、孕产/出行1，合计12", "名额分配必须承接供给缺口结论，不能按候选数量平均分配或凭类目偏好分配", "附件05缺口与名额参数、交付物类目名额分配/筛选总览", "缺口合计600,000件；原始名额2.92/1.96/2.02/1.94/2.08/1.08，取整后3/2/2/2/2/1，容差±0", "允许展示缺口率或优先级作辅助解释，但规定名额分配结果和合计闭合不得改变", "平均分配、名额合计不等于12、把递补席位计入正式名额或遗漏缺口占比——分配失败"],
    ["类目内排序与同分裁决正确", "合格候选在同类目内按总分降序排序；同分依次比较服务能力、供给能力、商家序号；MF-02因服务90分入选，MF-03因服务85分递补", "同分边界会影响正式名额归属，必须用事先声明的客观规则裁决", "附件01 R-06、附件04评分证据、交付物候选商评分测算/目标名单与递补/边界判例核验", "MF-02与MF-03总分均为86.50分，分差0；服务能力90对85，排名2对3，容差±0", "允许增加更细的同分说明，但不得改变总分、服务能力、供给能力、序号的既定优先级", "同分随机排序、按商家名称拼音排序、把MF-03误判入选或未识别同分边界——排序失败"],
    ["入选、递补与淘汰名单划分正确", "入选12家、递补6家、淘汰12家；入选+递补+淘汰=30；每类递补1家且不跨类目自动挪用", "名单分类决定招商触达资源投放和后续递补治理，必须互斥且闭合", "交付物筛选总览/目标名单与递补/递补机制设计/勾稽校验", "入选12、递补6、淘汰12；计数闭合差0；递补覆盖率100.000000%，容差±0", "允许按类目分页展示名单，但商家ID、类目、排名、名单类型和递补顺位必须完整", "名单总数不为30、重复列入同一商家、把递补当正式入选、跨类目挪用递补——名单失败"],
    ["边界案例识别正确", "识别FD-03恰为80.00压线合格、FD-04为79.95临界未达标、3条高分否决、MF-02/MF-03同分名额边界、MAT-03合格名额外淘汰", "边界判例决定规则是否被机械且一致地执行，是高分题的专业判断核心", "附件01验收口径、交付物边界判例核验/候选商评分测算", "10条判例全部通过；FD-03=80.00、FD-04=79.95、MAT-03=86.00但淘汰，容差±0", "允许增加其他判例，但规定的压线、同分、否决优先和名额末位判例不得缺失", "把80.00误判不合格、把79.95放进递补、忽略同分边界、把合格名额外商家误判入选——边界识别失败"],
    ["递补机制设计完整可执行", "递补触发、同类目激活顺序、3个工作日确认时限、激活前重跑否决、30天评分有效期、90天观察资格和名单冻结机制完整", "递补机制必须能在入选者退出或证据变化时直接执行，不能只列候补名单", "交付物递补机制设计/目标名单与递补、附件01 R-08", "6个递补顺位明确；激活确认时限3个工作日；未激活观察期90天，容差±0", "允许调整通知SLA表述为等价工作日口径，但同类目顺位、复核和冻结要求不得删除", "只给递补名单无激活规则、允许跨类目自动递补、激活前不复核否决证据、无确认时限——机制失败"],
    ["结果原因与类目闭合正确", "淘汰原因拆分为一票否决3、低于合格线4、名额外淘汰5；各类目候选、合格、入选、递补、淘汰闭合", "原因拆分能区分红线治理、评分不足和名额约束，是后续招商池运营的关键", "交付物筛选总览/类目名额分配/勾稽校验", "淘汰12=3+4+5；合格未获席位5家；类目计数闭合差、名额使用差、递补填充差均0，容差±0", "允许把低于合格线细分为分数不足/证据过期，但总口径必须能回升到规定三类", "只写‘不符合要求’、淘汰原因合计不等于淘汰数、类目汇总与明细不一致——闭合失败"],
    ["统计精度、公式与勾稽可追溯正确", "交付物使用真实Excel公式和OOXML缓存；候选、名额、名单、原因、判例和总分勾稽差为0；百分比保留6位小数", "招商名单会审需要审计级复核，静态截图或硬编码结果无法追溯", "交付物勾稽校验/分析说明，tmp/stats.json公式验证记录", "公式数=缓存数；回读误差0；16项勾稽全部通过；百分比6位小数，容差±0", "允许增加更多校验表，但不得减少候选、名额、结果、原因、判例和总分闭合项", "公式无缓存、回读非零误差、百分比精度不足、勾稽差非零或用静态文本替代公式——统计失败"],
    ["招商运营洞察与递补治理建议（加分项）", "基于实算结果提出至少1条可执行治理建议，例如对奶粉/辅食同分边界建立复核签认，或对5家合格未获席位商家建立90天观察池并优先用于名额扩容", "加分项考察把筛选底稿转化为招商运营节奏、风险控制和递补治理动作的能力", "交付物筛选总览/类目名额分配/递补机制设计", "建议必须引用具体类目、商家、分数、名额或递补数量；合格未获席位5家、同分边界2家，容差±0", "允许等价建议，如对孕产/出行高合格密度类目申请增补名额，或对高分否决商家建立黑名单复核留痕", "只复述入选名单、无数字支撑，或建议跨类目自动递补、豁免高分否决——不构成加分"],
]

spec = {
    "tid": TID, "s2": "平台招商工作流", "s3": "筛选目标商家名单", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "9年平台生态、类目运营与招商运营经验，主导过母婴类目招商供给缺口承接、候选商家池治理、一票否决核验、五维加权评分、类目名额分配和递补机制设计；熟悉售假前科、资质造假、黑名单关联证据链管理，以及同分末位、压线合格、名额末位和合格名额外等边界判例处理；能够把候选主档、风险证据、评分证据和缺口参数转化为可审计、可复算、可执行的目标招商名单。",
    "prompt": prompt,
    "attach_list": "附件01_目标商家筛选任务书与规则.xlsx；附件02_候选商家主档.xlsx；附件03_一票否决证据台账.xlsx；附件04_五维评分证据明细.xlsx；附件05_供给缺口与名额参数.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为目标商家名单筛选不是单一分数排序。附件01固化筛选边界、验收口径和能力说明；附件02提供30家候选商家的身份、类目、区域和供货规模；附件03提供售假前科、资质造假、黑名单关联三类一票否决确证证据，是名单淘汰红线；附件04提供五维评分明细及证据摘要，是加权总分唯一输入；附件05提供类目供给缺口、目标总席位、合格线、权重、排序与递补规则。缺任一附件，否决执行、评分计算、名额分配、同分裁决、边界判例或递补设计均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"{DELIVERABLE_NAME}（deliverables/，8个工作表：筛选总览/候选商评分测算/类目名额分配/目标名单与递补/递补机制设计/边界判例核验/勾稽校验/分析说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：筛选总览给出候选、合格、入选、递补、淘汰和原因拆分；候选商评分测算保留30家商家从五维输入、否决标记、加权总分到结果原因的完整公式链；类目名额分配呈现6个类目的缺口占比、原始名额、分配名额和结果闭合；目标名单与递补列出12家正式入选与6家递补商家；递补机制设计固定触发、顺位、时限、复核和冻结规则；边界判例核验覆盖10条压线、同分、高分否决、低分和名额外判例；勾稽校验保留16项计数、名额、原因、总分和队列闭合；分析说明保存规则、参数和附件源数据快照。该底稿是招商名单会审、触达排期和递补激活的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "招商运营专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|")
task_md = f'''---
title: 筛选目标商家名单 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选目标商家名单 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 筛选目标商家名单 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 根据招商供给缺口结论筛选目标招商名单。筛选基准日为 {ANALYSIS_DATE.isoformat()}，评分冻结日为 {SCORE_FREEZE_DATE.isoformat()}。候选池 30 家，覆盖 6 个母婴类目。任务链路为一票否决→五维加权评分→类目名额分配与排序→边界案例识别→递补机制设计→计数/名额/结果勾稽闭合。

## 场景边界

- 本题只做**目标商家名单筛选与递补机制设计**，不做商家入驻审批、签约材料核验或合作方案制定。
- 售假前科、资质造假、黑名单关联任一确证即淘汰，否决优先于任何分数。
- 加权总分 80.00 为合格线，下沿含；79.95 是临界未达标判例。
- 同分排序依次比较服务能力、供给能力、商家序号；不得随机裁决。
- 递补只在同类目队列内按顺位激活，不跨类目自动挪用。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 候选：{CANDIDATE_TOTAL}家；合格{ELIGIBLE_CNT}家；入选{SELECTED_CNT}家、递补{ALTERNATE_CNT}家、淘汰{ELIMINATED_CNT}家，计数闭合差0。
- 否决：{VETO_CNT}家；淘汰原因=一票否决{REASON_CNT['一票否决']}+低于合格线{REASON_CNT['低于合格线']}+名额外淘汰{REASON_CNT['名额外淘汰']}。
- 名额：目标{TARGET_SEATS}席；类目分配{'/'.join(str(CATS[c]['quota']) for c in CAT_ORDER)}；递补席位{ALTERNATE_CNT}个。
- 评分：候选总分合计{float(SCORE_TOTAL):.2f}分，平均{float(SCORE_AVG):.2f}分；入选总分合计{float(SELECTED_SCORE_SUM):.2f}分。
- 判例：80.00压线1家；同分名额边界2家；高分否决3家；边界核验{len(case_specs)}条全部通过。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_目标商家筛选任务书与规则.xlsx、附件02_候选商家主档.xlsx、附件03_一票否决证据台账.xlsx、附件04_五维评分证据明细.xlsx、附件05_供给缺口与名额参数.xlsx
- `deliverables/`（1）：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 筛选目标商家名单 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选目标商家名单

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 筛选目标商家名单 |
| 场景 | 目标商家筛选：一票否决+五维加权评分+类目名额分配排序+边界判例+递补机制 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：一票否决规则执行、五维加权评分计算、类目名额分配与排序、边界案例识别、递补机制设计。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 筛选基准日：{ANALYSIS_DATE.isoformat()}；评分冻结日：{SCORE_FREEZE_DATE.isoformat()}。
- 候选池：30家，6个类目各5家；目标名单总席位12个，每类递补席位1个。
- 一票否决：售假前科、资质造假、黑名单关联任一确证即淘汰，否决优先于分数。
- 评分：品牌力25%、供给能力25%、价格力20%、服务能力20%、配合度10%；80.00为合格线。
- 名额：按类目供给缺口占比分配12个正式席位；同类目内排序，同分按服务能力、供给能力、商家序号裁决。
- 递补：同类目固定顺位；触发后3个工作日确认；激活前重跑否决核验。

## 与同波题目的实质区隔

本题是“筛选目标商家名单”P1题，输入是招商供给缺口结论和候选商家池，输出是目标招商名单、递补队列和边界判例。它不做年度供给缺口量化、入驻审批、签约材料核验或KA合作方案制定；名单筛选结果不替代后续准入审批。

## 关键数字（stats.json实算）

- 候选{CANDIDATE_TOTAL}家、合格{ELIGIBLE_CNT}家；入选{SELECTED_CNT}家、递补{ALTERNATE_CNT}家、淘汰{ELIMINATED_CNT}家，闭合差0。
- 类目名额：{'、'.join(f'{cat}{CATS[cat]["quota"]}席' for cat in CAT_ORDER)}；缺口总量{fmt_int(TOTAL_GAP)}件。
- 淘汰原因：一票否决{REASON_CNT['一票否决']}家、低于合格线{REASON_CNT['低于合格线']}家、名额外淘汰{REASON_CNT['名额外淘汰']}家。
- 高分否决：NB-05总分93.00售假前科；FD-05总分85.00黑名单关联；SK-05总分84.00资质造假。
- 边界：FD-03总分80.00压线合格并递补；FD-04总分79.95临界未达标；MF-02/MF-03同为86.50，按服务能力90/85裁决。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_目标商家筛选任务书与规则.xlsx、附件02_候选商家主档.xlsx、附件03_一票否决证据台账.xlsx、附件04_五维评分证据明细.xlsx、附件05_供给缺口与名额参数.xlsx
- deliverables/：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表）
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
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

def jsonable(x):
    if isinstance(x, Decimal):
        return float(x)
    if isinstance(x, (date, datetime)):
        return x.isoformat()
    if isinstance(x, dict):
        return {k: jsonable(v) for k, v in x.items()}
    if isinstance(x, list):
        return [jsonable(v) for v in x]
    return x

CLOSURE_DIFFS = {
    "candidate_count": SELECTED_CNT + ALTERNATE_CNT + ELIMINATED_CNT - CANDIDATE_TOTAL,
    "quota_total": sum(CATS[c]["quota"] for c in CAT_ORDER) - TARGET_SEATS,
    "replacement_total": sum(CATS[c]["replacement"] for c in CAT_ORDER) - ALTERNATE_CNT,
    "reason_count": REASON_CNT["一票否决"] + REASON_CNT["低于合格线"] + REASON_CNT["名额外淘汰"] - ELIMINATED_CNT,
    "category_count": sum(CATS[c]["selected"] + CATS[c]["alternate"] + CATS[c]["eliminated"] - CATS[c]["candidates"] for c in CAT_ORDER),
    "category_selected": sum(CATS[c]["selected"] for c in CAT_ORDER) - SELECTED_CNT,
    "category_alternate": sum(CATS[c]["alternate"] for c in CAT_ORDER) - ALTERNATE_CNT,
    "category_eliminated": sum(CATS[c]["eliminated"] for c in CAT_ORDER) - ELIMINATED_CNT,
    "eligible_partition": ELIGIBLE_CNT + (CANDIDATE_TOTAL - ELIGIBLE_CNT) - CANDIDATE_TOTAL,
    "veto_partition": VETO_CNT + (CANDIDATE_TOTAL - VETO_CNT) - CANDIDATE_TOTAL,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

stats = {
    "tid": TID, "generated_date": TODAY, "analysis_date": ANALYSIS_DATE.isoformat(), "score_freeze_date": SCORE_FREEZE_DATE.isoformat(),
    "candidate_total": CANDIDATE_TOTAL, "category_total": len(CAT_ORDER), "target_seats": TARGET_SEATS,
    "replacement_seats_input_total": REPLACEMENT_SEATS_TOTAL,
    "passline_score": float(PASSLINE), "weights": jsonable(WEIGHTS),
    "total_supply_gap_units": TOTAL_GAP,
    "eligible_count": ELIGIBLE_CNT, "veto_count": VETO_CNT,
    "selected_count": SELECTED_CNT, "alternate_count": ALTERNATE_CNT, "eliminated_count": ELIMINATED_CNT,
    "selected_rate_pct6": pct6(rate(SELECTED_CNT, CANDIDATE_TOTAL)),
    "alternate_fill_rate_pct6": pct6(rate(ALTERNATE_CNT, REPLACEMENT_SEATS_TOTAL)),
    "result_counts": dict(RESULT_CNT), "reason_counts": dict(REASON_CNT),
    "score_total": float(SCORE_TOTAL), "score_average": float(SCORE_AVG),
    "selected_score_total": float(SELECTED_SCORE_SUM), "alternate_score_total": float(ALTERNATE_SCORE_SUM),
    "category_stats": {cat: jsonable({k: v for k, v in CATS[cat].items() if k != "cat"}) for cat in CAT_ORDER},
    "boundary_counts": dict(Counter(m["boundary"] or "无标记" for m in CANDIDATES)),
    "boundary_case_count": len(case_specs),
    "tie_boundary_merchants": [m["id"] for m in CANDIDATES if m["boundary"] == "同分名额边界"],
    "passline_merchants": [m["id"] for m in CANDIDATES if m["boundary"] == "恰压线合格"],
    "high_score_veto_merchants": [m["id"] for m in CANDIDATES if m["boundary"] == "高分否决判例"],
    "eligible_unallocated_total": REASON_CNT["名额外淘汰"],
    "selected_merchants": [{"rank": m["rank"], "id": m["id"], "name": m["name"], "cat": m["cat"], "score": float(m["score"]), "boundary": m["boundary"]} for m in SELECTED],
    "alternate_merchants": [{"queue": m["rank"] - m["quota"], "id": m["id"], "name": m["name"], "cat": m["cat"], "score": float(m["score"]), "boundary": m["boundary"]} for m in ALTERNATES],
    "merchant_summary": {m["id"]: {"cat": m["cat"], "score": float(m["score"]), "veto": m["veto"], "veto_reason": m["veto_reason"], "eligible": m["eligible"], "rank": m["rank"], "result": m["result"], "reason": m["reason"], "boundary": m["boundary"]} for m in CANDIDATES},
    "closure_differences": CLOSURE_DIFFS,
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "score_rounding": "Decimal ROUND_HALF_UP to 2dp", "brand_scan_hits": brand_hits,
}
json.dump(jsonable(stats), open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "selected": SELECTED_CNT, "alternates": ALTERNATE_CNT, "eliminated": ELIMINATED_CNT, "eligible": ELIGIBLE_CNT}, ensure_ascii=False))
