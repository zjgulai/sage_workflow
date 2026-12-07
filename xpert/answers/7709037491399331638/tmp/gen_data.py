#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037491399331638 检验实验指标差异：详情页视频化改版实验结转统计分析。"""
import json
import math
import os
import random
import re
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel
from scipy import stats as scipy_stats

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037491399331638"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
EXP_ID = "EXP-2026-PDP-VIDEO-118"
EXP_NAME = "详情页视频化改版"
EXP_START = date(2026, 10, 5)
EXP_END = date(2026, 11, 1)
FREEZE_TIME = "2026-11-02 09:00"
REPORT_DATE = date(2026, 11, 3)
TODAY = "2026-12-03"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def p6(x): return f"{float(x):.6f}"
def pct6(x): return f"{float(x) * 100:.6f}%"
def pp6(x): return f"{float(x) * 100:.6f}pp"
def yuan(x): return f"{float(x):,.2f}"

# ---------- 统计函数：全部程序复算 ----------
def norm_cdf(x):
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))

Z_CRIT = scipy_stats.norm.ppf(0.975)

def z_test(xc, nc, xt, nt):
    """双侧两比例 z 检验。方向定义为处理组-对照组。"""
    pc = xc / nc
    pt = xt / nt
    pooled = (xc + xt) / (nc + nt)
    se_pooled = math.sqrt(pooled * (1.0 - pooled) * (1.0 / nc + 1.0 / nt))
    diff = pt - pc
    z = diff / se_pooled
    p = math.erfc(abs(z) / math.sqrt(2.0))
    se_unpooled = math.sqrt(pc * (1.0 - pc) / nc + pt * (1.0 - pt) / nt)
    return {
        "xc": xc, "nc": nc, "xt": xt, "nt": nt,
        "pc": pc, "pt": pt, "diff": diff, "pooled": pooled,
        "se_pooled": se_pooled, "z": z, "p": p,
        "rel": pt / pc - 1.0,
        "se_unpooled": se_unpooled,
        "ci_lo": diff - Z_CRIT * se_unpooled,
        "ci_hi": diff + Z_CRIT * se_unpooled,
        "inverse_diff": z * se_pooled - diff,
        "sig_pos": 1 if p < 0.05 and diff > 0 else 0,
    }


def srm_test(nc, nt):
    total = nc + nt
    expected = total / 2.0
    ccontrib = (nc - expected) ** 2 / expected
    tcontrib = (nt - expected) ** 2 / expected
    chi2 = ccontrib + tcontrib
    p = float(scipy_stats.chi2.sf(chi2, 1))
    return {
        "nc": nc, "nt": nt, "total": total, "expected": expected,
        "control_contrib": ccontrib, "treatment_contrib": tcontrib,
        "chi2": chi2, "df": 1, "p": p,
        "pass": 1 if p >= 0.001 else 0,
        "inverse_imbalance": math.sqrt(chi2 * total),
        "actual_imbalance": abs(nc - nt),
        "inverse_diff": math.sqrt(chi2 * total) - abs(nc - nt),
    }


def mean_sd(values):
    return sum(values) / len(values), statistics.stdev(values)


def welch_t_test(control_values, treatment_values):
    nc, nt = len(control_values), len(treatment_values)
    mc, sc = mean_sd(control_values)
    mt, st = mean_sd(treatment_values)
    vc = sc * sc / nc
    vt = st * st / nt
    se = math.sqrt(vc + vt)
    diff = mt - mc
    t = diff / se
    df = (vc + vt) ** 2 / ((vc * vc) / (nc - 1) + (vt * vt) / (nt - 1))
    p = float(2.0 * scipy_stats.t.sf(abs(t), df))
    tcrit = float(scipy_stats.t.ppf(0.975, df))
    return {
        "nc": nc, "nt": nt, "mean_c": mc, "mean_t": mt,
        "sd_c": sc, "sd_t": st, "diff": diff, "se": se,
        "t": t, "df": df, "p": p, "tcrit": tcrit,
        "ci_lo": diff - tcrit * se, "ci_hi": diff + tcrit * se,
        "inverse_diff": t * se - diff,
        "sig_pos": 1 if p < 0.05 and diff > 0 else 0,
    }


def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

# ---------- 实验输入计数 ----------
CONTROL = {
    "sessions": 48000,
    "orders": 1536,
    "addcarts": 4800,
    "payment_attempts": 1600,
    "refunds": 78,
    "tickets": 40,
}
TREATMENT = {
    "sessions": 48500,
    "orders": 1690,
    "addcarts": 5150,
    "payment_attempts": 1755,
    "refunds": 91,
    "tickets": 49,
}
TOTAL_SESSIONS = CONTROL["sessions"] + TREATMENT["sessions"]
TOTAL_ORDERS = CONTROL["orders"] + TREATMENT["orders"]
MDE_REL = 0.04
ALPHA = 0.05
SRM_ALPHA = 0.001

# ---------- 28天分流与转化日明细：确定性分配，合计精确闭合 ----------
def allocate_total(total, weights):
    sw = sum(weights)
    raw = [total * w / sw for w in weights]
    base = [math.floor(x) for x in raw]
    rest = total - sum(base)
    order = sorted(range(len(weights)), key=lambda i: (raw[i] - base[i], -i), reverse=True)
    for i in order[:rest]:
        base[i] += 1
    assert sum(base) == total
    return base

WEEK = [1.09, 1.03, 0.96, 0.94, 0.98, 1.10, 1.12]
DATES = [EXP_START + timedelta(days=i) for i in range(28)]
WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
def wave_weights(group_shift=0, metric_shift=0):
    out = []
    for i in range(28):
        seasonal = WEEK[(i + group_shift) % 7]
        noise = 1.0 + ((i * 7 + metric_shift * 3 + group_shift) % 11 - 5) / 250.0
        out.append(seasonal * noise)
    return out

ALLOC = {}
for group_key, group in (("control", CONTROL), ("treatment", TREATMENT)):
    shift = 0 if group_key == "control" else 2
    ALLOC[group_key] = {
        "sessions": allocate_total(group["sessions"], wave_weights(shift, 1)),
        "orders": allocate_total(group["orders"], wave_weights(shift, 2)),
        "addcarts": allocate_total(group["addcarts"], wave_weights(shift, 3)),
    }
    fail_total = group["payment_attempts"] - group["orders"]
    fails = allocate_total(fail_total, wave_weights(shift, 4))
    ALLOC[group_key]["payment_attempts"] = [o + f for o, f in zip(ALLOC[group_key]["orders"], fails)]

DAILY_ROWS = []
for i, d in enumerate(DATES):
    for group_key, label in (("control", "对照组"), ("treatment", "处理组")):
        a = ALLOC[group_key]
        DAILY_ROWS.append({
            "date": d,
            "weekday": WEEKDAY_CN[d.weekday()],
            "group_key": group_key,
            "group": label,
            "sessions": a["sessions"][i],
            "orders": a["orders"][i],
            "addcarts": a["addcarts"][i],
            "payment_attempts": a["payment_attempts"][i],
        })
assert len(DAILY_ROWS) == 56
for key, group in (("control", CONTROL), ("treatment", TREATMENT)):
    rows = [r for r in DAILY_ROWS if r["group_key"] == key]
    assert sum(r["sessions"] for r in rows) == group["sessions"]
    assert sum(r["orders"] for r in rows) == group["orders"]
    assert sum(r["addcarts"] for r in rows) == group["addcarts"]
    assert sum(r["payment_attempts"] for r in rows) == group["payment_attempts"]
    assert all(r["payment_attempts"] >= r["orders"] for r in rows)

# ---------- 订单金额与售后明细 ----------
def generate_amounts(n, target_mean, seed):
    rng = random.Random(seed)
    raw = []
    for _ in range(n):
        x = rng.lognormvariate(math.log(245.0), 0.27)
        if rng.random() < 0.08:
            x *= 1.35
        raw.append(x)
    scale = target_mean / (sum(raw) / n)
    return [round(x * scale, 2) for x in raw]

CONTROL_AMOUNTS = generate_amounts(CONTROL["orders"], 268.0, 42)
TREATMENT_AMOUNTS = generate_amounts(TREATMENT["orders"], 280.0, 43)


def build_order_rows(group_key, prefix, amounts, refund_count, ticket_count, seed):
    rng = random.Random(seed)
    date_pool = []
    for d, cnt in zip(DATES, ALLOC[group_key]["orders"]):
        date_pool.extend([d] * cnt)
    assert len(date_pool) == len(amounts)
    rng.shuffle(date_pool)
    refund_idx = set(rng.sample(range(len(amounts)), refund_count))
    ticket_idx = set(rng.sample(range(len(amounts)), ticket_count))
    rows = []
    for i, (d, amount) in enumerate(zip(date_pool, amounts), 1):
        rows.append({
            "order_id": f"{prefix}-{i:04d}",
            "date": d,
            "group_key": group_key,
            "group": "对照组" if group_key == "control" else "处理组",
            "amount": amount,
            "refund_flag": 1 if i - 1 in refund_idx else 0,
            "ticket_flag": 1 if i - 1 in ticket_idx else 0,
        })
    return rows

ORDER_ROWS = (
    build_order_rows("control", "C", CONTROL_AMOUNTS, CONTROL["refunds"], CONTROL["tickets"], 20261005)
    + build_order_rows("treatment", "T", TREATMENT_AMOUNTS, TREATMENT["refunds"], TREATMENT["tickets"], 20261006)
)
assert len(ORDER_ROWS) == TOTAL_ORDERS
for key, group in (("control", CONTROL), ("treatment", TREATMENT)):
    rows = [r for r in ORDER_ROWS if r["group_key"] == key]
    assert len(rows) == group["orders"]
    assert sum(r["refund_flag"] for r in rows) == group["refunds"]
    assert sum(r["ticket_flag"] for r in rows) == group["tickets"]
    by_day = Counter(r["date"] for r in rows)
    assert all(by_day[d] == cnt for d, cnt in zip(DATES, ALLOC[key]["orders"]))

CONTROL_ORDER_ROWS = [r for r in ORDER_ROWS if r["group_key"] == "control"]
TREATMENT_ORDER_ROWS = [r for r in ORDER_ROWS if r["group_key"] == "treatment"]
CONTROL_VALUES = [r["amount"] for r in CONTROL_ORDER_ROWS]
TREATMENT_VALUES = [r["amount"] for r in TREATMENT_ORDER_ROWS]
CONTROL_REVENUE = money2(sum(D(str(r["amount"])) for r in CONTROL_ORDER_ROWS))
TREATMENT_REVENUE = money2(sum(D(str(r["amount"])) for r in TREATMENT_ORDER_ROWS))
TOTAL_REVENUE = money2(sum(D(str(r["amount"])) for r in ORDER_ROWS))
REVENUE_RECONCILIATION_DIFF = money2(TOTAL_REVENUE - (CONTROL_REVENUE + TREATMENT_REVENUE))
assert REVENUE_RECONCILIATION_DIFF == Decimal("0.00")

# ---------- 实算统计量 ----------
SRM = srm_test(CONTROL["sessions"], TREATMENT["sessions"])
CVR = z_test(CONTROL["orders"], CONTROL["sessions"], TREATMENT["orders"], TREATMENT["sessions"])
ATC = z_test(CONTROL["addcarts"], CONTROL["sessions"], TREATMENT["addcarts"], TREATMENT["sessions"])
PAY = z_test(CONTROL["orders"], CONTROL["payment_attempts"], TREATMENT["orders"], TREATMENT["payment_attempts"])
REFUND = z_test(CONTROL["refunds"], CONTROL["orders"], TREATMENT["refunds"], TREATMENT["orders"])
TICKET = z_test(CONTROL["tickets"], CONTROL["orders"], TREATMENT["tickets"], TREATMENT["orders"])
AOV = welch_t_test(CONTROL_VALUES, TREATMENT_VALUES)

# 同期对照基线。连续指标基线均值围绕对照组实测均值设计，偏差由程序复算。
BASELINE = {
    "cvr": {"num": 378, "den": 12000, "value": 378 / 12000, "mode": "relative", "tolerance": 0.05},
    "addcart": {"num": 1188, "den": 12000, "value": 1188 / 12000, "mode": "relative", "tolerance": 0.05},
    "aov": {"num": None, "den": 378, "value": round(AOV["mean_c"] * 0.998, 2), "mode": "relative", "tolerance": 0.05},
    "refund": {"num": 19, "den": 378, "value": 19 / 378, "mode": "absolute", "tolerance": 0.005},
    "payment": {"num": 378, "den": 395, "value": 378 / 395, "mode": "absolute", "tolerance": 0.005},
    "ticket": {"num": 9, "den": 378, "value": 9 / 378, "mode": "absolute", "tolerance": 0.005},
}
CONTROL_BASELINE_VALUES = {
    "cvr": CVR["pc"],
    "addcart": ATC["pc"],
    "aov": AOV["mean_c"],
    "refund": REFUND["pc"],
    "payment": PAY["pc"],
    "ticket": TICKET["pc"],
}
BASELINE_CHECKS = {}
for key, spec in BASELINE.items():
    control_value = CONTROL_BASELINE_VALUES[key]
    if spec["mode"] == "relative":
        deviation = (control_value - spec["value"]) / spec["value"]
        inverse = spec["value"] + deviation * spec["value"] - control_value
    else:
        deviation = control_value - spec["value"]
        inverse = spec["value"] + deviation - control_value
    BASELINE_CHECKS[key] = {
        "control": control_value,
        "baseline": spec["value"],
        "deviation": deviation,
        "mode": spec["mode"],
        "tolerance": spec["tolerance"],
        "pass": 1 if abs(deviation) <= spec["tolerance"] else 0,
        "inverse": inverse,
    }
assert all(v["pass"] == 1 for v in BASELINE_CHECKS.values())

# 护栏恶化判定：统计显著且越过预注册业务阈值。
GUARDRAILS = {
    "payment": {
        "label": "支付成功率", "direction": "下降为恶化", "stat": PAY,
        "threshold": -0.01, "threshold_hit": 1 if PAY["diff"] <= -0.01 else 0,
        "sig": 1 if PAY["p"] < ALPHA else 0,
    },
    "refund": {
        "label": "退款率", "direction": "上升为恶化", "stat": REFUND,
        "threshold": 0.01, "threshold_hit": 1 if REFUND["diff"] >= 0.01 else 0,
        "sig": 1 if REFUND["p"] < ALPHA else 0,
    },
    "ticket": {
        "label": "客服退款工单率", "direction": "相对上升为恶化", "stat": TICKET,
        "threshold": 0.20, "threshold_hit": 1 if TICKET["rel"] >= 0.20 else 0,
        "sig": 1 if TICKET["p"] < ALPHA else 0,
    },
}
for item in GUARDRAILS.values():
    item["breach"] = 1 if item["sig"] and item["threshold_hit"] else 0
assert sum(x["breach"] for x in GUARDRAILS.values()) == 0
BASELINE_PASS = 1 if sum(x["pass"] for x in BASELINE_CHECKS.values()) == len(BASELINE_CHECKS) else 0
GUARD_PASS = 1 if sum(x["breach"] for x in GUARDRAILS.values()) == 0 else 0
PRIMARY_POSITIVE = 1 if CVR["p"] < ALPHA and CVR["diff"] > 0 and CVR["rel"] >= MDE_REL else 0
assert SRM["pass"] == 1 and PRIMARY_POSITIVE == 1 and GUARD_PASS == 1 and BASELINE_PASS == 1
FINAL_DECISION = "有效：建议全量上线"
if not SRM["pass"]:
    FINAL_DECISION = "实验无效：分流失配，禁止解读效果"
elif CVR["p"] < ALPHA and CVR["diff"] > 0 and CVR["rel"] >= MDE_REL:
    if not GUARD_PASS:
        FINAL_DECISION = "核心提升但护栏恶化：禁止全量"
    elif not BASELINE_PASS:
        FINAL_DECISION = "基线异常：先排查数据质量"
elif not (CVR["p"] < ALPHA and CVR["diff"] > 0 and CVR["rel"] >= MDE_REL):
    FINAL_DECISION = "未达到显著正向：不建议上线"
assert FINAL_DECISION == "有效：建议全量上线"

# ---------- 边界判例输入与程序复算 ----------
BOUNDARY_INPUTS = [
    {"case_id": "B01", "case": "临界显著性判例", "group": "对照组", "sessions": 5000, "orders": 187, "refunds": 9},
    {"case_id": "B01", "case": "临界显著性判例", "group": "处理组", "sessions": 5000, "orders": 226, "refunds": 11},
    {"case_id": "B02", "case": "分流漂移判例", "group": "对照组", "sessions": 49470, "orders": 1550, "refunds": 78},
    {"case_id": "B02", "case": "分流漂移判例", "group": "处理组", "sessions": 50530, "orders": 1700, "refunds": 85},
    {"case_id": "B03", "case": "核心提升与护栏冲突判例", "group": "对照组", "sessions": 100000, "orders": 3100, "refunds": 155},
    {"case_id": "B03", "case": "核心提升与护栏冲突判例", "group": "处理组", "sessions": 100000, "orders": 3500, "refunds": 217},
]
BOUNDARY = {}
for cid in ("B01", "B02", "B03"):
    rows = [r for r in BOUNDARY_INPUTS if r["case_id"] == cid]
    c, t = rows[0], rows[1]
    srm = srm_test(c["sessions"], t["sessions"])
    cvr = z_test(c["orders"], c["sessions"], t["orders"], t["sessions"])
    refund = z_test(c["refunds"], c["orders"], t["refunds"], t["orders"])
    breach = 1 if refund["diff"] >= 0.01 and refund["p"] < ALPHA else 0
    if srm["p"] < SRM_ALPHA:
        decision = "SRM无效"
    elif cvr["p"] < ALPHA and cvr["diff"] > 0:
        decision = "核心提升但护栏恶化" if breach else "显著正向"
    else:
        decision = "不显著或负向"
    BOUNDARY[cid] = {
        "case": rows[0]["case"], "control": c, "treatment": t,
        "srm": srm, "cvr": cvr, "refund": refund,
        "refund_breach": breach, "decision": decision,
        "p6": xl_round(cvr["p"], 6),
    }
assert xl_round(BOUNDARY["B01"]["cvr"]["p"], 6) == 0.05 and BOUNDARY["B01"]["cvr"]["p"] < 0.05
assert BOUNDARY["B02"]["srm"]["p"] < SRM_ALPHA and BOUNDARY["B02"]["decision"] == "SRM无效"
assert BOUNDARY["B03"]["cvr"]["p"] < ALPHA and BOUNDARY["B03"]["refund_breach"] == 1
assert BOUNDARY["B03"]["decision"] == "核心提升但护栏恶化"

# ---------- xlsx 助手 ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
PCT6_FMT = "0.000000%"
P6_FMT = "0.000000"
NUM2 = "0.00"
INT = "#,##0"
CACHE, EXPECT = {}, {}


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


def make_sheet(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name)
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
        start = 5 + len(rows)
        for k, note in enumerate(notes, start):
            ws.cell(k, 1, note).font = NF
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
    for (sheet, coord), value in CACHE.items():
        byfile.setdefault(sm[sheet], {})[coord] = value
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            coord = c.attrib.get("r")
            if coord not in vals:
                continue
            value = vals[coord]
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            if isinstance(value, bool):
                c.attrib["t"] = "b"
                ve.text = "1" if value else "0"
            elif isinstance(value, str):
                c.attrib["t"] = "str"
                ve.text = value
            else:
                c.attrib.pop("t", None)
                if isinstance(value, int):
                    ve.text = str(value)
                else:
                    ve.text = format(float(value), ".15g")
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in files.items():
            z.writestr(name, blob)
    CACHE.clear()

# ---------- 独立公式语义校验器 ----------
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


def xsum(args):
    return sum((float(v) for v in flatten(args)), 0.0)


def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)


def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f"__L{len(literals) - 1}__"
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace("NORM.S.DIST", "NORM_S_DIST")
    expr = expr.replace("CHISQ.DIST.RT", "CHISQ_DIST_RT")
    expr = expr.replace("T.DIST.2T", "T_DIST_2T")
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace("$", "")
        last = match.group(3) or match.group(5)
        if last:
            return f"CELL({sheet!r},{first!r},{last.replace('$', '')!r})"
        return f"CELL({sheet!r},{first!r})"
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr)
    expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f"__L{i}__", literal)

    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack:
                raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw

    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)

    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
        "AND": lambda *args: all(flatten(args)),
        "OR": lambda *args: any(flatten(args)),
        "SUM": lambda *args: sum((float(v) for a in args for v in flatten(a)), 0.0),
        "ROUND": xl_round,
        "ABS": abs,
        "SQRT": math.sqrt,
        "MIN": lambda *args: min(flatten(args)),
        "MAX": lambda *args: max(flatten(args)),
        "AVERAGE": lambda *args: sum(float(v) for a in args for v in flatten(a)) / len([v for a in args for v in flatten(a)]),
        "NORM_S_DIST": lambda x, cumulative=True: norm_cdf(float(x)),
        "CHISQ_DIST_RT": lambda x, df: float(scipy_stats.chi2.sf(float(x), float(df))),
        "T_DIST_2T": lambda x, df: float(2.0 * scipy_stats.t.sf(abs(float(x)), float(df))),
    }
    return eval(expr, {"__builtins__": {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _f in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:8], sorted(expected_keys - actual_keys)[:8])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        if diff <= 1e-12:
            diff = 0.0
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook()
wb.remove(wb.active)
make_sheet(wb, "实验任务书", f"{ENTITY} · {EXP_ID} 实验结案任务书", ["项目", "内容"], [
    ["实验主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["实验编号与名称", f"{EXP_ID} · {EXP_NAME}"],
    ["实验状态", "已完结；统计结转冻结时点为 " + FREEZE_TIME],
    ["实验周期", f"{EXP_START.isoformat()} 至 {EXP_END.isoformat()}，共28天"],
    ["分流设计", "合格详情页会话按50%/50%分配至对照组与处理组"],
    ["处理方案", "详情页首屏静态图文替换为短视频导购模块；其余链路保持不变"],
    ["主指标", "订单转化率CVR=支付成功订单数÷合格详情页会话数"],
    ["次指标", "加购率、订单实付金额AOV"],
    ["护栏指标", "退款率、支付成功率、客服退款工单率"],
    ["输出", "实验结转统计检验报告.xlsx"],
], [24, 110])
make_sheet(wb, "检验规则", f"{ENTITY} · 预注册统计检验规则", ["规则ID", "对象", "方法与统计量", "判定阈值", "未通过后果"], [
    ["R01", "SRM样本比率", "卡方拟合优度检验；期望分流50%/50%；df=1", "p<0.001判分流失配", "实验无效，禁止解读效果"],
    ["R02", "比率指标", "双侧两比例z检验；合并比例估计标准误", "α=0.05；效应方向为处理组-对照组", "按方向与显著性进入判定矩阵"],
    ["R03", "连续指标AOV", "Welch双样本t检验；不假设等方差", "α=0.05；报告t、df、p、95%CI", "只作次指标佐证"],
    ["R04", "主指标实用性", "CVR相对提升须达到MDE", "相对提升≥4.000000%", "低于MDE不进入全量建议"],
    ["R05", "退款率护栏", "先按双侧z检验报告p，再按业务方向判定", "恶化=绝对差≥+1.000000pp且p<0.05", "禁止全量上线"],
    ["R06", "支付成功率护栏", "先按双侧z检验报告p，再按业务方向判定", "恶化=绝对差≤-1.000000pp且p<0.05", "禁止全量上线"],
    ["R07", "客服退款工单率护栏", "先按双侧z检验报告p，再按业务方向判定", "恶化=相对上升≥20.000000%且p<0.05", "禁止全量上线"],
    ["R08", "同期基线sanity check", "实验对照组对同期未入组holdout基线", "CVR/加购率/AOV相对偏差≤5%；护栏绝对偏差≤0.500000pp", "先排查数据质量，不得直接上线"],
    ["R09", "p值精度", "判定使用未舍入p值；报告展示6位小数", "不得先四舍五入再比较", "避免临界判例误判"],
], [10, 22, 58, 34, 34])
make_sheet(wb, "判定矩阵", f"{ENTITY} · 实验判定矩阵与上线规则", ["顺序", "条件", "判定", "动作"], [
    [1, "SRM未通过", "实验无效", "排查分流、埋点与机器人流量；不得用本实验估计效果"],
    [2, "SRM通过；主指标未显著正向或低于MDE", "未达到放量标准", "不建议上线；复盘功效、成熟期和细分异质性"],
    [3, "SRM通过；主指标显著正向且达到MDE；任一护栏恶化", "核心提升但护栏恶化", "禁止全量；定位恶化来源，修复后重新实验或限流验证"],
    [4, "SRM通过；主指标显著正向且达到MDE；护栏全部通过；基线异常", "基线异常", "先排查数据质量与外部冲击"],
    [5, "SRM通过；主指标显著正向且达到MDE；护栏全部通过；基线通过", "有效", "建议全量上线，并保留上线后监控"],
    [6, "主指标显著负向", "负向", "回滚处理方案"],
], [8, 72, 26, 78])
make_sheet(wb, "精度口径", f"{ENTITY} · 复算与报告精度口径", ["项目", "口径"], [
    ["p值", "统计程序保留完整双精度；报告单元格显示6位小数"],
    ["百分比", "比率与百分比均显示6位小数；百分比值以小数存储并用百分号格式展示"],
    ["金额", "订单金额以2位小数存储；汇总使用Decimal+ROUND_HALF_UP复核"],
    ["双向复算", "z检验用z×SE反推率差；SRM用sqrt(χ²×N)反推分流不平衡量；t检验用t×SE反推均值差"],
    ["边界比较", "显著性判定使用未舍入p值，不用展示值代替原始统计量"],
], [22, 112])
wb.save(os.path.join(ATT, "附件01_实验结案任务书与判定规则.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
make_sheet(wb, "日明细", f"{ENTITY} · 实验分流与转化日明细", ["日期", "星期", "组别", "合格会话数", "支付成功订单数", "加购人数", "支付发起次数"],
           [[r["date"], r["weekday"], r["group"], r["sessions"], r["orders"], r["addcarts"], r["payment_attempts"]] for r in DAILY_ROWS],
           [14, 10, 12, 14, 16, 12, 14], {1: "yyyy-mm-dd", 4: INT, 5: INT, 6: INT, 7: INT},
           ["口径说明：每行是一个日期×组别单元格；支付成功订单数同时是支付成功率分子；支付发起次数含失败与重试。"])
make_sheet(wb, "字段口径", f"{ENTITY} · 日明细字段口径", ["字段", "定义"], [
    ["合格会话数", "进入实验分流且完成详情页有效曝光的会话；机器人、内部员工与重复刷新已剔除"],
    ["支付成功订单数", "会话归因窗口内支付成功且未取消的订单数"],
    ["加购人数", "会话内发生至少一次加入购物车动作的去重用户数"],
    ["支付发起次数", "收银台支付尝试次数；同一订单重试会重复计数"],
    ["归因窗口", "曝光后24小时内同用户同设备归因；跨设备不重复计入"],
], [24, 112])
wb.save(os.path.join(ATT, "附件02_实验分流与转化日明细.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
make_sheet(wb, "订单明细", f"{ENTITY} · 订单金额与售后明细", ["订单ID", "日期", "组别", "订单实付金额", "退款标记", "客服退款工单标记"],
           [[r["order_id"], r["date"], r["group"], r["amount"], r["refund_flag"], r["ticket_flag"]] for r in ORDER_ROWS],
           [14, 14, 12, 14, 12, 18], {2: "yyyy-mm-dd", 4: NUM2, 5: INT, 6: INT},
           ["口径说明：退款标记=实验归因订单在结案前发起退款；客服退款工单标记=同一订单产生退款相关客服工单；二者可重叠。"])
make_sheet(wb, "字段口径", f"{ENTITY} · 订单明细字段口径", ["字段", "定义"], [
    ["订单实付金额", "用户实际支付金额，含商品金额与运费，扣除支付前优惠；不扣除退款"],
    ["退款标记", "1=结案前发起退款；分子用于退款率，分母为支付成功订单数"],
    ["客服退款工单标记", "1=结案前产生退款相关客服工单；分子用于客服退款工单率，分母为支付成功订单数"],
    ["AOV", "订单实付金额的算术均值；使用订单级明细计算样本均值与样本标准差"],
], [24, 112])
wb.save(os.path.join(ATT, "附件03_订单金额与售后明细.xlsx"))

# 事前四周基线仅是 sanity 背景，不用于主检验。
PREBASELINE_ROWS = [
    ["2026-W40", "2026-09-07~2026-09-13", 11200, 352, 1109, 370, 18, 9, 266.80],
    ["2026-W41", "2026-09-14~2026-09-20", 11500, 363, 1137, 382, 19, 9, 267.40],
    ["2026-W42", "2026-09-21~2026-09-27", 11800, 371, 1165, 390, 19, 10, 267.10],
    ["2026-W43", "2026-09-28~2026-10-04", 12100, 382, 1196, 402, 20, 10, 267.90],
]
wb = openpyxl.Workbook()
wb.remove(wb.active)
make_sheet(wb, "事前四周基线", f"{ENTITY} · 详情页事前四周基线", ["周", "日期范围", "合格会话数", "支付成功订单数", "加购人数", "支付发起次数", "退款订单数", "客服退款工单数", "AOV"],
           PREBASELINE_ROWS, [12, 28, 14, 16, 12, 14, 12, 16, 12], {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: NUM2})
ws_base = make_sheet(wb, "同期对照基线", f"{ENTITY} · 实验同期未入组holdout基线", ["指标", "分子", "分母", "基线值", "比较方式", "容差"], [
    ["订单转化率CVR", BASELINE["cvr"]["num"], BASELINE["cvr"]["den"], BASELINE["cvr"]["value"], "相对偏差", 0.05],
    ["加购率", BASELINE["addcart"]["num"], BASELINE["addcart"]["den"], BASELINE["addcart"]["value"], "相对偏差", 0.05],
    ["订单实付金额AOV", "订单金额均值", BASELINE["aov"]["den"], BASELINE["aov"]["value"], "相对偏差", 0.05],
    ["退款率", BASELINE["refund"]["num"], BASELINE["refund"]["den"], BASELINE["refund"]["value"], "绝对偏差", 0.005],
    ["支付成功率", BASELINE["payment"]["num"], BASELINE["payment"]["den"], BASELINE["payment"]["value"], "绝对偏差", 0.005],
    ["客服退款工单率", BASELINE["ticket"]["num"], BASELINE["ticket"]["den"], BASELINE["ticket"]["value"], "绝对偏差", 0.005],
], [24, 16, 14, 16, 14, 12], {4: PCT6_FMT, 6: PCT6_FMT},
    ["口径说明：holdout为同期未入组且满足相同流量资质的5%保留流量；AOV基线值为订单级金额均值。"])
ws_base.cell(6, 4).number_format = NUM2
make_sheet(wb, "基线口径", f"{ENTITY} · sanity check口径", ["项目", "口径"], [
    ["对照组比较", "只比较实验对照组与同期holdout，不用处理组替代；避免把处理效果误判为外部漂移"],
    ["相对偏差", "(实验对照组值-同期基线值)÷同期基线值；适用于CVR、加购率、AOV"],
    ["绝对偏差", "实验对照组值-同期基线值；适用于退款率、支付成功率、客服退款工单率"],
    ["事前基线用途", "事前四周仅用于观察季节性与异常跳点，不作为显著性检验分母"],
], [24, 112])
wb.save(os.path.join(ATT, "附件04_历史基线与同期对照.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
make_sheet(wb, "判例输入", f"{ENTITY} · 边界判例输入矩阵", ["判例ID", "判例名称", "组别", "合格会话数", "支付成功订单数", "退款订单数"],
           [[r["case_id"], r["case"], r["group"], r["sessions"], r["orders"], r["refunds"]] for r in BOUNDARY_INPUTS],
           [12, 30, 12, 16, 16, 14], {4: INT, 5: INT, 6: INT},
           ["口径说明：本表只给判定压力测试输入计数，不给检验结果；退款率分母为同组支付成功订单数。"])
make_sheet(wb, "判例说明", f"{ENTITY} · 边界判例设计意图", ["判例ID", "压力点", "必须暴露的判定风险"], [
    ["B01", "临界显著性", "展示6位小数时贴近0.05；必须使用未舍入p值判定"],
    ["B02", "分流漂移", "即使表观转化提升，SRM未通过时实验也无效"],
    ["B03", "核心与护栏冲突", "主指标显著正向但退款率恶化时禁止全量上线"],
], [12, 28, 92])
wb.save(os.path.join(ATT, "附件05_边界判例输入矩阵.xlsx"))

# ---------- deliverable：真实公式 + OOXML 缓存 ----------
wb = openpyxl.Workbook()
wb.remove(wb.active)
SNAP = "输入数据快照"
ws = wb.create_sheet(SNAP)
ws.cell(1, 1, f"{ENTITY} · 检验输入数据快照（由附件数据程序聚合）").font = TF
ws.merge_cells("A1:H1")
for j, h in enumerate(["比率指标", "对照分子", "对照分母", "处理分子", "处理分母", "口径"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
RATIO_INPUTS = [
    ("订单转化率CVR", CONTROL["orders"], CONTROL["sessions"], TREATMENT["orders"], TREATMENT["sessions"], "订单÷会话"),
    ("加购率", CONTROL["addcarts"], CONTROL["sessions"], TREATMENT["addcarts"], TREATMENT["sessions"], "加购人数÷会话"),
    ("支付成功率", CONTROL["orders"], CONTROL["payment_attempts"], TREATMENT["orders"], TREATMENT["payment_attempts"], "支付成功订单÷支付发起"),
    ("退款率", CONTROL["refunds"], CONTROL["orders"], TREATMENT["refunds"], TREATMENT["orders"], "退款订单÷支付成功订单"),
    ("客服退款工单率", CONTROL["tickets"], CONTROL["orders"], TREATMENT["tickets"], TREATMENT["orders"], "工单订单÷支付成功订单"),
]
for i, row in enumerate(RATIO_INPUTS, 4):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, fmt=INT if j in (2, 3, 4, 5) and isinstance(v, int) else None)
put(ws, 10, 1, "连续指标输入", bold=True)
for j, h in enumerate(["指标", "对照n", "对照均值", "对照样本SD", "处理n", "处理均值", "处理样本SD"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
for j, v in enumerate(["订单实付金额AOV", AOV["nc"], AOV["mean_c"], AOV["sd_c"], AOV["nt"], AOV["mean_t"], AOV["sd_t"]], 1):
    put(ws, 12, j, v, fmt=NUM2 if j in (3, 4, 6, 7) else (INT if j in (2, 5) else None))
put(ws, 15, 1, "SRM输入", bold=True)
for j, h in enumerate(["组别", "观察会话", "期望占比"], 1):
    put(ws, 16, j, h, bold=True, fill=HDR)
put(ws, 17, 1, "对照组"); put(ws, 17, 2, CONTROL["sessions"], fmt=INT); put(ws, 17, 3, 0.5, fmt=PCT6_FMT)
put(ws, 18, 1, "处理组"); put(ws, 18, 2, TREATMENT["sessions"], fmt=INT); put(ws, 18, 3, 0.5, fmt=PCT6_FMT)
put(ws, 20, 1, "同期基线输入", bold=True)
for j, h in enumerate(["指标", "实验对照值", "同期基线值", "容差", "模式"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR)
BASE_ROWS = {}
for i, key in enumerate(["cvr", "addcart", "aov", "refund", "payment", "ticket"], 22):
    BASE_ROWS[key] = i
    labels = {"cvr": "订单转化率CVR", "addcart": "加购率", "aov": "订单实付金额AOV", "refund": "退款率", "payment": "支付成功率", "ticket": "客服退款工单率"}
    vals = [labels[key], BASELINE_CHECKS[key]["control"], BASELINE_CHECKS[key]["baseline"], BASELINE_CHECKS[key]["tolerance"], "相对" if BASELINE_CHECKS[key]["mode"] == "relative" else "绝对"]
    for j, v in enumerate(vals, 1):
        fmt = PCT6_FMT if key != "aov" and j in (2, 3, 4) else (NUM2 if key == "aov" and j in (2, 3) else (PCT6_FMT if key == "aov" and j == 4 else None))
        put(ws, i, j, v, fmt=fmt)
put(ws, 30, 1, "边界判例输入", bold=True)
for j, h in enumerate(["判例ID", "组别", "会话", "订单", "退款"], 1):
    put(ws, 31, j, h, bold=True, fill=HDR)
BOUNDARY_SNAP_ROWS = {}
for i, r in enumerate(BOUNDARY_INPUTS, 32):
    BOUNDARY_SNAP_ROWS[(r["case_id"], r["group"])] = i
    for j, v in enumerate([r["case_id"], r["group"], r["sessions"], r["orders"], r["refunds"]], 1):
        put(ws, i, j, v, fmt=INT if j in (3, 4, 5) else None)
put(ws, 40, 1, "审计输入", bold=True)
for j, h in enumerate(["项目", "实际值", "期望值"], 1):
    put(ws, 41, j, h, bold=True, fill=HDR)
AUDIT_INPUT_ROWS = {
    "daily_rows": 42,
    "order_rows": 43,
    "refund_flags": 44,
    "ticket_flags": 45,
    "boundary_rows": 46,
    "revenue": 47,
}
AUDIT_INPUTS = [
    ("日明细行数", len(DAILY_ROWS), 56),
    ("订单明细行数", len(ORDER_ROWS), TOTAL_ORDERS),
    ("退款标记合计", sum(r["refund_flag"] for r in ORDER_ROWS), CONTROL["refunds"] + TREATMENT["refunds"]),
    ("客服工单标记合计", sum(r["ticket_flag"] for r in ORDER_ROWS), CONTROL["tickets"] + TREATMENT["tickets"]),
    ("边界判例行数", len(BOUNDARY_INPUTS), 6),
    ("订单金额合计", float(TOTAL_REVENUE), float(money2(CONTROL_REVENUE + TREATMENT_REVENUE))),
]
for i, row in enumerate(AUDIT_INPUTS, 42):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, fmt=NUM2 if j in (2, 3) and row[0] == "订单金额合计" else (INT if j in (2, 3) else None))
autowidth(ws, [28, 18, 18, 18, 18, 22, 18, 18])
wrap_all(ws, 1)

# SRM检验
ws = wb.create_sheet("SRM检验")
ws.cell(1, 1, f"{ENTITY} · SRM样本比率卡方检验").font = TF
ws.merge_cells("A1:D1")
for j, h in enumerate(["项目", "数值", "公式/口径", "复算说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
srm_rows = [
    ("对照组观察会话", (f"='{SNAP}'!B17", SRM["nc"]), INT, "输入快照", "来自附件02日明细聚合"),
    ("处理组观察会话", (f"='{SNAP}'!B18", SRM["nt"]), INT, "输入快照", "来自附件02日明细聚合"),
    ("合计会话", ("=B4+B5", SRM["total"]), INT, "对照+处理", "计数闭合"),
    ("每组期望会话", ("=B6*0.5", SRM["expected"]), NUM2, "50%/50%", "期望可不为整数"),
    ("对照组卡方贡献", ("=(B4-B7)*(B4-B7)/B7", SRM["control_contrib"]), P6_FMT, "(O-E)*(O-E)/E", "手算项"),
    ("处理组卡方贡献", ("=(B5-B7)*(B5-B7)/B7", SRM["treatment_contrib"]), P6_FMT, "(O-E)*(O-E)/E", "手算项"),
    ("SRM卡方χ²", ("=SUM(B8:B9)", SRM["chi2"]), P6_FMT, "两组贡献求和", "正向复算"),
    ("自由度", ("=1", 1), INT, "组数2-1", "df=1"),
    ("p值", ("=CHISQ.DIST.RT(B10,B11)", SRM["p"]), P6_FMT, "右尾概率", "报告6位小数"),
    ("SRM通过标记", ("=IF(B12>=0.001,1,0)", SRM["pass"]), INT, "p≥0.001", "1=通过"),
    ("反推分流不平衡量", ("=SQRT(B10*B6)", SRM["inverse_imbalance"]), NUM2, "sqrt(χ²×N)", "反向复算"),
    ("实际分流不平衡量", ("=ABS(B4-B5)", SRM["actual_imbalance"]), INT, "|对照-处理|", "手算验证"),
    ("反向复算差", ("=B14-B15", SRM["inverse_diff"]), P6_FMT, "反推值-实际值", "必须为0"),
]
for i, (label, val, fmt, formula_note, note) in enumerate(srm_rows, 4):
    put(ws, i, 1, label)
    put(ws, i, 2, val, fmt=fmt)
    put(ws, i, 3, formula_note)
    put(ws, i, 4, note)
autowidth(ws, [26, 18, 28, 34])
wrap_all(ws, 1)

# 比率指标检验
ws = wb.create_sheet("比率指标检验")
ws.cell(1, 1, f"{ENTITY} · 比率指标双侧两比例z检验").font = TF
ws.merge_cells("A1:Q1")
ratio_headers = ["指标", "对照分子", "对照分母", "处理分子", "处理分母", "对照率", "处理率", "绝对差", "合并比例", "合并SE", "z统计量", "p值", "相对提升", "95%CI下限", "95%CI上限", "z反推差", "显著正向"]
for j, h in enumerate(ratio_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
RATIO_STATS = [("订单转化率CVR", CVR), ("加购率", ATC), ("支付成功率", PAY), ("退款率", REFUND), ("客服退款工单率", TICKET)]
RATIO_SHEET_ROWS = {}
for idx, (label, st) in enumerate(RATIO_STATS, 4):
    RATIO_SHEET_ROWS[label] = idx
    src = idx
    vals = [
        label,
        (f"='{SNAP}'!B{src}", st["xc"]), (f"='{SNAP}'!C{src}", st["nc"]),
        (f"='{SNAP}'!D{src}", st["xt"]), (f"='{SNAP}'!E{src}", st["nt"]),
        (f"=B{idx}/C{idx}", st["pc"]), (f"=D{idx}/E{idx}", st["pt"]),
        (f"=G{idx}-F{idx}", st["diff"]),
        (f"=(B{idx}+D{idx})/(C{idx}+E{idx})", st["pooled"]),
        (f"=SQRT(I{idx}*(1-I{idx})*(1/C{idx}+1/E{idx}))", st["se_pooled"]),
        (f"=H{idx}/J{idx}", st["z"]),
        (f"=2*(1-NORM.S.DIST(ABS(K{idx}),TRUE))", st["p"]),
        (f"=H{idx}/F{idx}", st["rel"]),
        (f"=H{idx}-{Z_CRIT:.15g}*SQRT(F{idx}*(1-F{idx})/C{idx}+G{idx}*(1-G{idx})/E{idx})", st["ci_lo"]),
        (f"=H{idx}+{Z_CRIT:.15g}*SQRT(F{idx}*(1-F{idx})/C{idx}+G{idx}*(1-G{idx})/E{idx})", st["ci_hi"]),
        (f"=K{idx}*J{idx}-H{idx}", st["inverse_diff"]),
        (f"=IF(AND(L{idx}<0.05,H{idx}>0),1,0)", st["sig_pos"]),
    ]
    for j, v in enumerate(vals, 1):
        if j in (2, 3, 4, 5):
            fmt = INT
        elif j in (6, 7, 8, 9, 13, 14, 15):
            fmt = PCT6_FMT
        elif j in (10, 11, 12, 16):
            fmt = P6_FMT
        else:
            fmt = None
        put(ws, idx, j, v, fmt=fmt)
autowidth(ws, [22, 13, 13, 13, 13, 14, 14, 14, 14, 14, 12, 12, 14, 14, 14, 14, 12])
wrap_all(ws, 1)
ws.freeze_panes = "B4"

# 连续指标t检验
ws = wb.create_sheet("连续指标t检验")
ws.cell(1, 1, f"{ENTITY} · 订单实付金额AOV Welch t检验").font = TF
ws.merge_cells("A1:P1")
cont_headers = ["指标", "对照n", "对照均值", "对照SD", "处理n", "处理均值", "处理SD", "均值差", "Welch SE", "t统计量", "自由度", "p值", "95%CI下限", "95%CI上限", "t反推差", "显著正向"]
for j, h in enumerate(cont_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
cont_vals = [
    "订单实付金额AOV",
    (f"='{SNAP}'!B12", AOV["nc"]), (f"='{SNAP}'!C12", AOV["mean_c"]), (f"='{SNAP}'!D12", AOV["sd_c"]),
    (f"='{SNAP}'!E12", AOV["nt"]), (f"='{SNAP}'!F12", AOV["mean_t"]), (f"='{SNAP}'!G12", AOV["sd_t"]),
    ("=F4-C4", AOV["diff"]),
    ("=SQRT(D4*D4/B4+G4*G4/E4)", AOV["se"]),
    ("=H4/I4", AOV["t"]),
    ("=(D4*D4/B4+G4*G4/E4)*(D4*D4/B4+G4*G4/E4)/((D4*D4/B4)*(D4*D4/B4)/(B4-1)+(G4*G4/E4)*(G4*G4/E4)/(E4-1))", AOV["df"]),
    ("=T.DIST.2T(ABS(J4),K4)", AOV["p"]),
    (f"=H4-{AOV['tcrit']:.15g}*I4", AOV["ci_lo"]),
    (f"=H4+{AOV['tcrit']:.15g}*I4", AOV["ci_hi"]),
    ("=J4*I4-H4", AOV["inverse_diff"]),
    ("=IF(AND(L4<0.05,H4>0),1,0)", AOV["sig_pos"]),
]
for j, v in enumerate(cont_vals, 1):
    fmt = INT if j in (2, 5, 16) else (P6_FMT if j in (4, 7, 9, 10, 11, 12, 15) else (NUM2 if j in (3, 6, 8, 13, 14) else None))
    put(ws, 4, j, v, fmt=fmt)
put(ws, 6, 1, "复核口径")
put(ws, 6, 2, "AOV使用订单级明细计算样本均值与样本标准差；Welch方法不假设等方差；t临界值由自由度程序计算。")
ws.merge_cells("B6:P6")
autowidth(ws, [22, 12, 14, 14, 12, 14, 14, 14, 14, 12, 14, 12, 14, 14, 14, 12])
wrap_all(ws, 1)

# 护栏与基线核验
ws = wb.create_sheet("护栏与基线核验")
ws.cell(1, 1, f"{ENTITY} · 护栏恶化判定与同期基线sanity check").font = TF
ws.merge_cells("A1:M1")
guard_headers = ["指标", "恶化方向", "对照率", "处理率", "绝对差", "相对变化", "z统计量", "p值", "阈值", "统计显著", "阈值命中", "恶化判定", "z反推差"]
for j, h in enumerate(guard_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
guard_rows = [
    ("支付成功率", "下降为恶化", PAY, 6, -0.01, "payment"),
    ("退款率", "上升为恶化", REFUND, 7, 0.01, "refund"),
    ("客服退款工单率", "相对上升为恶化", TICKET, 8, 0.20, "ticket"),
]
for row, (label, direction, st, ratio_row, threshold, key) in enumerate(guard_rows, 4):
    if key == "payment":
        threshold_formula = f"=IF(E{row}<=-0.01,1,0)"
    elif key == "refund":
        threshold_formula = f"=IF(E{row}>=0.01,1,0)"
    else:
        threshold_formula = f"=IF(F{row}>=0.2,1,0)"
    g = GUARDRAILS[key]
    vals = [
        label, direction,
        (f"='比率指标检验'!F{ratio_row}", st["pc"]), (f"='比率指标检验'!G{ratio_row}", st["pt"]),
        (f"='比率指标检验'!H{ratio_row}", st["diff"]), (f"='比率指标检验'!M{ratio_row}", st["rel"]),
        (f"='比率指标检验'!K{ratio_row}", st["z"]), (f"='比率指标检验'!L{ratio_row}", st["p"]),
        threshold,
        (f"=IF(H{row}<0.05,1,0)", g["sig"]),
        (threshold_formula, g["threshold_hit"]),
        (f"=IF(AND(J{row}=1,K{row}=1),1,0)", g["breach"]),
        (f"=G{row}*'比率指标检验'!J{ratio_row}-E{row}", st["inverse_diff"]),
    ]
    for j, v in enumerate(vals, 1):
        fmt = PCT6_FMT if j in (3, 4, 5, 6, 9) else (P6_FMT if j in (7, 8, 13) else (INT if j in (10, 11, 12) else None))
        put(ws, row, j, v, fmt=fmt)
put(ws, 8, 1, "护栏总体通过标记", bold=True)
put(ws, 8, 2, ("=IF(SUM(L4:L6)=0,1,0)", GUARD_PASS), fmt=INT)
put(ws, 8, 3, "1=三个护栏均未恶化；任一恶化即禁止全量")
ws.merge_cells("C8:M8")
for j, h in enumerate(["指标", "实验对照值", "同期基线值", "偏差", "模式", "容差", "通过", "反向复算差"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
base_labels = {"cvr": "订单转化率CVR", "addcart": "加购率", "aov": "订单实付金额AOV", "refund": "退款率", "payment": "支付成功率", "ticket": "客服退款工单率"}
for row, key in enumerate(["cvr", "addcart", "aov", "refund", "payment", "ticket"], 12):
    chk = BASELINE_CHECKS[key]
    src = BASE_ROWS[key]
    if chk["mode"] == "relative":
        dev_formula = f"=(B{row}-C{row})/C{row}"
        inv_formula = f"=C{row}+D{row}*C{row}-B{row}"
        mode_cn = "相对"
    else:
        dev_formula = f"=B{row}-C{row}"
        inv_formula = f"=C{row}+D{row}-B{row}"
        mode_cn = "绝对"
    vals = [
        base_labels[key],
        (f"='{SNAP}'!B{src}", chk["control"]), (f"='{SNAP}'!C{src}", chk["baseline"]),
        (dev_formula, chk["deviation"]), mode_cn, (f"='{SNAP}'!D{src}", chk["tolerance"]),
        (f"=IF(ABS(D{row})<=F{row},1,0)", chk["pass"]),
        (inv_formula, chk["inverse"]),
    ]
    for j, v in enumerate(vals, 1):
        if key == "aov":
            fmt = NUM2 if j in (2, 3) else (PCT6_FMT if j in (4, 6) else (P6_FMT if j == 8 else None))
        else:
            fmt = PCT6_FMT if j in (2, 3, 4, 6) else (P6_FMT if j == 8 else None)
        if j == 7:
            fmt = INT
        put(ws, row, j, v, fmt=fmt)
put(ws, 19, 1, "基线总体通过标记", bold=True)
put(ws, 19, 2, ("=IF(SUM(G12:G17)=6,1,0)", BASELINE_PASS), fmt=INT)
put(ws, 19, 3, "1=六项同期基线sanity check全部通过")
ws.merge_cells("C19:H19")
autowidth(ws, [24, 20, 16, 16, 16, 16, 12, 12, 14, 12, 12, 12, 14])
wrap_all(ws, 1)

# 边界判例复算
ws = wb.create_sheet("边界判例复算")
ws.cell(1, 1, f"{ENTITY} · 边界判例双向复算").font = TF
ws.merge_cells("A1:AA1")
b_headers = ["判例", "对照会话", "处理会话", "对照订单", "处理订单", "对照退款", "处理退款", "合计会话", "每组期望", "SRMχ²", "SRM p", "对照CVR", "处理CVR", "CVR差", "合并比例", "合并SE", "z统计量", "CVR p", "p值6dp", "对照退款率", "处理退款率", "退款差", "退款p", "退款恶化", "判例结论", "SRM反推差", "z反推差"]
for j, h in enumerate(b_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, cid in enumerate(("B01", "B02", "B03"), 4):
    b = BOUNDARY[cid]
    cr = BOUNDARY_SNAP_ROWS[(cid, "对照组")]
    tr = BOUNDARY_SNAP_ROWS[(cid, "处理组")]
    c, t = b["control"], b["treatment"]
    srm, cvr, ref = b["srm"], b["cvr"], b["refund"]
    refund_pooled = (c["refunds"] + t["refunds"]) / (c["orders"] + t["orders"])
    refund_se = math.sqrt(refund_pooled * (1 - refund_pooled) * (1 / c["orders"] + 1 / t["orders"]))
    decision_formula = f'=IF(K{row}<0.001,"SRM无效",IF(AND(R{row}<0.05,N{row}>0),IF(X{row}=1,"核心提升但护栏恶化","显著正向"),"不显著或负向"))'
    vals = [
        cid,
        (f"='{SNAP}'!C{cr}", c["sessions"]), (f"='{SNAP}'!C{tr}", t["sessions"]),
        (f"='{SNAP}'!D{cr}", c["orders"]), (f"='{SNAP}'!D{tr}", t["orders"]),
        (f"='{SNAP}'!E{cr}", c["refunds"]), (f"='{SNAP}'!E{tr}", t["refunds"]),
        (f"=B{row}+C{row}", srm["total"]), (f"=H{row}*0.5", srm["expected"]),
        (f"=(B{row}-I{row})*(B{row}-I{row})/I{row}+(C{row}-I{row})*(C{row}-I{row})/I{row}", srm["chi2"]),
        (f"=CHISQ.DIST.RT(J{row},1)", srm["p"]),
        (f"=D{row}/B{row}", cvr["pc"]), (f"=E{row}/C{row}", cvr["pt"]),
        (f"=M{row}-L{row}", cvr["diff"]),
        (f"=(D{row}+E{row})/(B{row}+C{row})", cvr["pooled"]),
        (f"=SQRT(O{row}*(1-O{row})*(1/B{row}+1/C{row}))", cvr["se_pooled"]),
        (f"=N{row}/P{row}", cvr["z"]),
        (f"=2*(1-NORM.S.DIST(ABS(Q{row}),TRUE))", cvr["p"]),
        (f"=ROUND(R{row},6)", b["p6"]),
        (f"=F{row}/D{row}", ref["pc"]), (f"=G{row}/E{row}", ref["pt"]),
        (f"=U{row}-T{row}", ref["diff"]),
        (f"=2*(1-NORM.S.DIST(ABS((U{row}-T{row})/SQRT(((F{row}+G{row})/(D{row}+E{row}))*(1-(F{row}+G{row})/(D{row}+E{row}))*(1/D{row}+1/E{row}))),TRUE))", ref["p"]),
        (f"=IF(AND(V{row}>=0.01,W{row}<0.05),1,0)", b["refund_breach"]),
        (decision_formula, b["decision"]),
        (f"=SQRT(J{row}*H{row})-ABS(B{row}-C{row})", srm["inverse_diff"]),
        (f"=Q{row}*P{row}-N{row}", cvr["inverse_diff"]),
    ]
    for j, v in enumerate(vals, 1):
        if j in (2, 3, 4, 5, 6, 7, 8, 24):
            fmt = INT
        elif j in (12, 13, 14, 15, 20, 21, 22):
            fmt = PCT6_FMT
        elif j in (9, 10, 11, 16, 17, 18, 19, 23, 26, 27):
            fmt = P6_FMT
        else:
            fmt = None
        put(ws, row, j, v, fmt=fmt)
autowidth(ws, [10] + [14] * 26)
wrap_all(ws, 1)
ws.freeze_panes = "B4"

# 实验判定与建议
ws = wb.create_sheet("实验判定与建议")
ws.cell(1, 1, f"{ENTITY} · 判定链与上线建议").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["顺序", "判定环节", "证据值", "通过标记", "判定说明", "动作"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
decision_rows = [
    [1, "SRM样本比率检验", ("='SRM检验'!B12", SRM["p"]), ("='SRM检验'!B13", SRM["pass"]), "p≥0.001才允许解释实验效果", "未通过则作废"],
    [2, "主指标显著正向", ("='比率指标检验'!L4", CVR["p"]), ("=IF(AND('比率指标检验'!L4<0.05,'比率指标检验'!H4>0),1,0)", 1 if CVR["p"] < ALPHA and CVR["diff"] > 0 else 0), "双侧p<0.05且处理组高于对照组", "未通过则不放量"],
    [3, "达到MDE", ("='比率指标检验'!M4", CVR["rel"]), ("=IF('比率指标检验'!M4>=0.04,1,0)", 1 if CVR["rel"] >= MDE_REL else 0), "相对提升至少4.000000%", "低于MDE不放量"],
    [4, "护栏指标", ("='护栏与基线核验'!B8", GUARD_PASS), ("='护栏与基线核验'!B8", GUARD_PASS), "退款率、支付成功率、客服工单率均无恶化", "任一恶化禁止全量"],
    [5, "同期基线", ("='护栏与基线核验'!B19", BASELINE_PASS), ("='护栏与基线核验'!B19", BASELINE_PASS), "六项sanity check全部通过", "异常先查数据质量"],
]
for i, row in enumerate(decision_rows, 4):
    for j, v in enumerate(row, 1):
        fmt = P6_FMT if j == 3 and i in (4, 5) else (PCT6_FMT if j == 3 and i == 6 else (INT if j in (1, 4) else None))
        put(ws, i, j, v, fmt=fmt)
final_formula = "=IF('SRM检验'!B12<0.001,\"实验无效：分流失配，禁止解读效果\",IF(AND('比率指标检验'!L4<0.05,'比率指标检验'!H4>0,'比率指标检验'!M4>=0.04),IF('护栏与基线核验'!B8=0,\"核心提升但护栏恶化：禁止全量\",IF('护栏与基线核验'!B19=0,\"基线异常：先排查数据质量\",\"有效：建议全量上线\")),\"未达到显著正向：不建议上线\"))"
put(ws, 10, 1, "最终判定", bold=True)
put(ws, 10, 2, (final_formula, FINAL_DECISION))
ws.merge_cells("B10:F10")
put(ws, 12, 1, "上线建议", bold=True)
put(ws, 12, 2, "按判定矩阵执行全量上线；上线后前7天保留5% holdout，监控CVR、AOV、退款率、支付成功率和客服退款工单率。")
ws.merge_cells("B12:F12")
put(ws, 13, 1, "监控触发线", bold=True)
put(ws, 13, 2, "上线后退款率较实验对照组上升≥1.000000pp、支付成功率下降≥1.000000pp或客服退款工单率相对上升≥20.000000%时，立即暂停扩量并复盘视频模块。")
ws.merge_cells("B13:F13")
put(ws, 14, 1, "复盘边界", bold=True)
put(ws, 14, 2, "本结论只覆盖详情页视频化改版的28天实验窗口；不得外推至大促极端流量、搜索排序变更或价格促销叠加场景。")
ws.merge_cells("B14:F14")
autowidth(ws, [10, 26, 20, 12, 52, 30])
wrap_all(ws, 1)

# 勾稽与审计
ws = wb.create_sheet("勾稽与审计")
ws.cell(1, 1, f"{ENTITY} · 计数、金额与双向复算勾稽").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["审计项", "左侧值", "右侧值", "勾稽差", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
audit_rows = [
    ("日明细行数", (f"='{SNAP}'!B42", len(DAILY_ROWS)), (f"='{SNAP}'!C42", 56), ("=B4-C4", 0), "28天×2组=56行"),
    ("订单明细行数", (f"='{SNAP}'!B43", len(ORDER_ROWS)), (f"='{SNAP}'!C43", TOTAL_ORDERS), ("=B5-C5", 0), "订单行数=两组订单合计"),
    ("退款标记合计", (f"='{SNAP}'!B44", CONTROL["refunds"] + TREATMENT["refunds"]), (f"='{SNAP}'!C44", CONTROL["refunds"] + TREATMENT["refunds"]), ("=B6-C6", 0), "订单明细退款标记=输入计数"),
    ("客服工单标记合计", (f"='{SNAP}'!B45", CONTROL["tickets"] + TREATMENT["tickets"]), (f"='{SNAP}'!C45", CONTROL["tickets"] + TREATMENT["tickets"]), ("=B7-C7", 0), "订单明细工单标记=输入计数"),
    ("边界判例行数", (f"='{SNAP}'!B46", len(BOUNDARY_INPUTS)), (f"='{SNAP}'!C46", 6), ("=B8-C8", 0), "3个判例×2组=6行"),
    ("订单金额合计", (f"='{SNAP}'!B47", float(TOTAL_REVENUE)), (f"='{SNAP}'!C47", float(money2(CONTROL_REVENUE + TREATMENT_REVENUE))), ("=B9-C9", 0), "金额勾稽差=0.00"),
    ("SRM反向复算", ("='SRM检验'!B14", SRM["inverse_imbalance"]), ("='SRM检验'!B15", SRM["actual_imbalance"]), ("=B10-C10", SRM["inverse_diff"]), "sqrt(χ²×N)反推分流不平衡量"),
    ("CVR z反向复算", ("='比率指标检验'!K4*'比率指标检验'!J4", CVR["z"] * CVR["se_pooled"]), ("='比率指标检验'!H4", CVR["diff"]), ("=B11-C11", CVR["inverse_diff"]), "z×SE反推率差"),
    ("AOV t反向复算", ("='连续指标t检验'!J4*'连续指标t检验'!I4", AOV["t"] * AOV["se"]), ("='连续指标t检验'!H4", AOV["diff"]), ("=B12-C12", AOV["inverse_diff"]), "t×SE反推均值差"),
]
for i, row in enumerate(audit_rows, 4):
    for j, v in enumerate(row, 1):
        fmt = NUM2 if i == 9 and j in (2, 3, 4) else (P6_FMT if j in (2, 3, 4) and i >= 10 else (INT if j in (2, 3, 4) and i < 9 else None))
        put(ws, i, j, v, fmt=fmt)
autowidth(ws, [28, 18, 18, 14, 70])
wrap_all(ws, 1)

# 检验结论总览（放最后但移到首张之后）
ws = wb.create_sheet("检验结论总览")
ws.cell(1, 1, f"{ENTITY} · {EXP_ID} 实验结转统计检验报告").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["检验项", "对照组", "处理组/统计量", "效应或统计量", "p值", "判定"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
summary_rows = [
    ["SRM样本比率", ("='SRM检验'!B4", SRM["nc"]), ("='SRM检验'!B5", SRM["nt"]), ("='SRM检验'!B10", SRM["chi2"]), ("='SRM检验'!B12", SRM["p"]), ("=IF('SRM检验'!B13=1,\"通过\",\"未通过\")", "通过")],
    ["订单转化率CVR", ("='比率指标检验'!F4", CVR["pc"]), ("='比率指标检验'!G4", CVR["pt"]), ("='比率指标检验'!H4", CVR["diff"]), ("='比率指标检验'!L4", CVR["p"]), ("=IF(AND('比率指标检验'!L4<0.05,'比率指标检验'!H4>0),\"显著正向\",\"未显著正向\")", "显著正向")],
    ["加购率", ("='比率指标检验'!F5", ATC["pc"]), ("='比率指标检验'!G5", ATC["pt"]), ("='比率指标检验'!H5", ATC["diff"]), ("='比率指标检验'!L5", ATC["p"]), ("=IF(AND('比率指标检验'!L5<0.05,'比率指标检验'!H5>0),\"显著正向\",\"未显著正向\")", "显著正向" if ATC["p"] < ALPHA and ATC["diff"] > 0 else "未显著正向")],
    ["订单实付金额AOV", ("='连续指标t检验'!C4", AOV["mean_c"]), ("='连续指标t检验'!F4", AOV["mean_t"]), ("='连续指标t检验'!H4", AOV["diff"]), ("='连续指标t检验'!L4", AOV["p"]), ("=IF(AND('连续指标t检验'!L4<0.05,'连续指标t检验'!H4>0),\"显著正向\",\"未显著正向\")", "显著正向" if AOV["p"] < ALPHA and AOV["diff"] > 0 else "未显著正向")],
    ["退款率护栏", ("='比率指标检验'!F7", REFUND["pc"]), ("='比率指标检验'!G7", REFUND["pt"]), ("='比率指标检验'!H7", REFUND["diff"]), ("='比率指标检验'!L7", REFUND["p"]), ("=IF('护栏与基线核验'!L5=0,\"未恶化\",\"恶化\")", "未恶化")],
    ["支付成功率护栏", ("='比率指标检验'!F6", PAY["pc"]), ("='比率指标检验'!G6", PAY["pt"]), ("='比率指标检验'!H6", PAY["diff"]), ("='比率指标检验'!L6", PAY["p"]), ("=IF('护栏与基线核验'!L4=0,\"未恶化\",\"恶化\")", "未恶化")],
    ["客服退款工单率护栏", ("='比率指标检验'!F8", TICKET["pc"]), ("='比率指标检验'!G8", TICKET["pt"]), ("='比率指标检验'!M8", TICKET["rel"]), ("='比率指标检验'!L8", TICKET["p"]), ("=IF('护栏与基线核验'!L6=0,\"未恶化\",\"恶化\")", "未恶化")],
    ["同期基线sanity check", "6项", ("='护栏与基线核验'!B19", BASELINE_PASS), "最大偏差在容差内", "—", ("=IF('护栏与基线核验'!B19=1,\"通过\",\"未通过\")", "通过")],
]
for i, row in enumerate(summary_rows, 4):
    for j, v in enumerate(row, 1):
        if i in (5, 6, 8, 9, 10) and j in (2, 3, 4):
            fmt = PCT6_FMT
        elif i == 7 and j in (2, 3, 4):
            fmt = NUM2
        elif i == 4 and j in (2, 3):
            fmt = INT
        elif j == 5 and isinstance(v, tuple):
            fmt = P6_FMT
        elif j == 4 and i == 4:
            fmt = P6_FMT
        else:
            fmt = None
        put(ws, i, j, v, fmt=fmt)
put(ws, 13, 1, "最终判定", bold=True)
put(ws, 13, 2, ("='实验判定与建议'!B10", FINAL_DECISION))
ws.merge_cells("B13:F13")
put(ws, 14, 1, "上线建议", bold=True)
put(ws, 14, 2, "建议全量上线；保留5% holdout观察7天，并按退款率、支付成功率、客服退款工单率三条护栏触发线执行暂停扩量。")
ws.merge_cells("B14:F14")
autowidth(ws, [28, 18, 20, 20, 14, 18])
wrap_all(ws, 1)
# 调整 sheet 顺序：总览在前，输入快照居中可审计。
wb._sheets = [wb["检验结论总览"], wb["SRM检验"], wb["比率指标检验"], wb["连续指标t检验"], wb["护栏与基线核验"], wb["边界判例复算"], wb["实验判定与建议"], wb["勾稽与审计"], wb[SNAP]]

# 公式语义校验、写缓存、回读零误差
formula_semantics_max_error = validate_formula_semantics(wb)
formula_count = len(EXPECT)
deliverable_name = "实验结转统计检验报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
save_cached(wb, deliverable_path)
wf = openpyxl.load_workbook(deliverable_path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
wv = openpyxl.load_workbook(deliverable_path, data_only=True)
readback_errors = []
for (sheet, coord), expected in EXPECT.items():
    got = wv[sheet][coord].value
    if isinstance(expected, str):
        ok = got == expected
        diff = 0.0 if ok else None
    else:
        try:
            diff = abs(float(got) - float(expected))
            ok = diff <= 1e-7
        except Exception:
            diff = None
            ok = False
    if not ok:
        readback_errors.append((sheet, coord, expected, got))
assert not readback_errors, readback_errors[:10]
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(deliverable_path) as z:
    wr = ET.fromstring(z.read("xl/workbook.xml"))
    rel = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    formulas_by_file = {}
    for (sheet, coord) in EXPECT:
        formulas_by_file.setdefault(sm[sheet], set()).add(coord)
    for fn, coords in formulas_by_file.items():
        root = ET.fromstring(z.read(fn))
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") in coords and c.find(f"{{{ns}}}v") is not None:
                cached += 1
assert cached == formula_count, (cached, formula_count)

# ---------- stats/spec/TASK/docs ----------
stats_core = {
    "experiment": {"id": EXP_ID, "name": EXP_NAME, "start": EXP_START.isoformat(), "end": EXP_END.isoformat(), "freeze_time": FREEZE_TIME, "days": 28},
    "group_totals": {"control": CONTROL, "treatment": TREATMENT},
    "srm": {k: SRM[k] for k in ("nc", "nt", "total", "expected", "control_contrib", "treatment_contrib", "chi2", "df", "p", "pass", "inverse_imbalance", "actual_imbalance", "inverse_diff")},
    "ratio_tests": {
        "cvr": CVR, "addcart": ATC, "payment_success": PAY, "refund_rate": REFUND, "ticket_rate": TICKET,
    },
    "aov_welch": AOV,
    "guardrails": {k: {"label": v["label"], "threshold": v["threshold"], "sig": v["sig"], "threshold_hit": v["threshold_hit"], "breach": v["breach"]} for k, v in GUARDRAILS.items()},
    "baseline_checks": BASELINE_CHECKS,
    "boundary_cases": {
        cid: {
            "case": BOUNDARY[cid]["case"],
            "srm_p": BOUNDARY[cid]["srm"]["p"],
            "cvr_z": BOUNDARY[cid]["cvr"]["z"],
            "cvr_p": BOUNDARY[cid]["cvr"]["p"],
            "cvr_p_6dp": BOUNDARY[cid]["p6"],
            "refund_diff": BOUNDARY[cid]["refund"]["diff"],
            "refund_p": BOUNDARY[cid]["refund"]["p"],
            "refund_breach": BOUNDARY[cid]["refund_breach"],
            "decision": BOUNDARY[cid]["decision"],
        } for cid in ("B01", "B02", "B03")
    },
    "decision": {"primary_positive": PRIMARY_POSITIVE, "guard_pass": GUARD_PASS, "baseline_pass": BASELINE_PASS, "final": FINAL_DECISION},
    "counts": {
        "daily_rows": len(DAILY_ROWS), "order_rows": len(ORDER_ROWS), "boundary_rows": len(BOUNDARY_INPUTS),
        "total_sessions": TOTAL_SESSIONS, "total_orders": TOTAL_ORDERS,
        "refund_flags": sum(r["refund_flag"] for r in ORDER_ROWS), "ticket_flags": sum(r["ticket_flag"] for r in ORDER_ROWS),
    },
    "revenue": {"control": float(CONTROL_REVENUE), "treatment": float(TREATMENT_REVENUE), "total": float(TOTAL_REVENUE), "reconciliation_diff": float(REVENUE_RECONCILIATION_DIFF)},
}
# Decimal不能直接被json序列化的兜底：ratio/aov均为float；输入计数为int。

skill_desc = "业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。"
roles = "数据分析师、实验平台运营、增长产品经理、独立站运营、电商运营经理、CRO专员"
ability_options = "SRM样本比率检验 ||| 比率指标显著性检验 ||| 连续指标t检验 ||| 护栏指标恶化判定 ||| 同期基线sanity check ||| 实验判定与上线建议 [6/6]"

prompt = f"""你是{ENTITY}数据分析师。{EXP_ID}（{EXP_NAME}）已经完结，实验窗口为{EXP_START.isoformat()}至{EXP_END.isoformat()}，统计结转冻结时点为{FREEZE_TIME}。请基于附件完成实验结转统计分析，输出《实验结转统计检验报告.xlsx》，供增长评审会判定是否全量上线。

现提供：附件01实验结案任务书与判定规则；附件02实验分流与转化日明细（28天×2组）；附件03订单金额与售后明细（订单级金额、退款和客服工单标记）；附件04历史基线与同期对照；附件05边界判例输入矩阵。

请完成：①按R01执行SRM样本比率卡方检验，列明观察值、期望值、两组卡方贡献、χ²、df、p值，并用sqrt(χ²×N)反推分流不平衡量做手算验证；②对订单转化率CVR执行双侧两比例z检验，给出各组比率、绝对差、合并比例、合并SE、z统计量、未舍入p值、6位小数p值、相对提升和95%CI，并用z×SE反推率差；③对加购率按同口径复算，对订单实付金额AOV执行Welch双样本t检验，给出n、均值、样本标准差、Welch SE、t、df、p、95%CI和t×SE反向复算；④按附件01方向阈值判定退款率、支付成功率、客服退款工单率是否恶化；⑤用实验对照组对同期未入组holdout基线执行sanity check，区分相对偏差与绝对偏差；⑥按判定矩阵给出最终实验判定和上线建议；⑦复算附件05三个边界判例，说明临界p值、SRM漂移、核心提升但护栏恶化时的判定差异。

注意：所有统计量必须可由附件独立复算，不得虚构数据。p值报告6位小数，但显著性比较必须使用未舍入p值；比率、百分比和偏差显示6位小数；金额用Decimal+ROUND_HALF_UP复核2位小数。z/t/SRM统计量必须双向可复算，所有计数和金额勾稽差必须为0。附件05只作判定压力测试，不得混入本实验结论。"""

steps = [
    "锁定预注册规则：读取附件01，确认50%/50%分流、SRM阈值p<0.001、双侧α=0.05、MDE=4.000000%、三类护栏方向阈值、同期基线容差和p值精度规则。",
    "聚合实验输入：复核附件02的28天×2组日明细，汇总会话、订单、加购和支付发起次数；复核附件03订单级金额、退款和客服工单标记，完成行数、分子分母和金额勾稽。",
    "执行SRM与比率检验：手算两组期望和卡方贡献，得到χ²与p；对CVR和加购率执行双侧两比例z检验，并用z×SE反推率差完成双向验证。",
    "执行连续指标检验：由订单级金额计算n、均值、样本标准差，按Welch公式计算SE、t、df、p和95%CI，并用t×SE反推均值差。",
    "判定护栏与基线：按退款率、支付成功率、客服退款工单率方向阈值判定恶化；用实验对照组对同期holdout做六项sanity check。",
    "套用判定矩阵：按SRM→主指标显著性与MDE→护栏→基线的顺序得出实验判定，输出是否全量上线及上线后监控触发线。",
    "复算边界判例：对附件05三个判例分别计算SRM、CVR z检验和退款护栏，验证临界p值不先舍入、SRM漂移优先作废、核心提升但护栏恶化禁止全量。",
]

golden = f"""《实验结转统计检验报告》目标结论
（{ENTITY} · {EXP_ID} · {EXP_NAME} · 冻结时点{FREEZE_TIME}）

一、最终判定
SRM通过，主指标订单转化率CVR显著正向且达到4.000000% MDE，三项护栏均未恶化，六项同期基线sanity check全部通过。按预注册判定矩阵，最终判定为：{FINAL_DECISION}。建议全量上线，并在上线后前7天保留5% holdout监控CVR、AOV、退款率、支付成功率和客服退款工单率。

二、SRM样本比率检验
对照组会话{CONTROL['sessions']:,}，处理组会话{TREATMENT['sessions']:,}，合计{SRM['total']:,}，每组期望{SRM['expected']:,.2f}。对照组卡方贡献{SRM['control_contrib']:.6f}，处理组卡方贡献{SRM['treatment_contrib']:.6f}，χ²={SRM['chi2']:.6f}，df=1，p={p6(SRM['p'])}。p≥0.001，分流有效。反向验证sqrt(χ²×N)={SRM['inverse_imbalance']:.2f}，与实际不平衡量{SRM['actual_imbalance']}一致，复算差{SRM['inverse_diff']:.6f}。

三、主指标与次指标
CVR对照组{CVR['pc']*100:.6f}%（{CONTROL['orders']:,}/{CONTROL['sessions']:,}），处理组{CVR['pt']*100:.6f}%（{TREATMENT['orders']:,}/{TREATMENT['sessions']:,}），绝对差{CVR['diff']*100:.6f}pp，相对提升{CVR['rel']*100:.6f}%。合并比例{CVR['pooled']:.8f}，合并SE{CVR['se_pooled']:.8f}，z={CVR['z']:.6f}，未舍入p={CVR['p']:.9f}，报告p={p6(CVR['p'])}，95%CI为[{CVR['ci_lo']*100:.6f}pp,{CVR['ci_hi']*100:.6f}pp]。z×SE反推率差复算差{CVR['inverse_diff']:.6f}。
加购率对照组{ATC['pc']*100:.6f}%，处理组{ATC['pt']*100:.6f}%，相对提升{ATC['rel']*100:.6f}%，z={ATC['z']:.6f}，p={p6(ATC['p'])}，方向与主指标一致。
AOV对照组{AOV['mean_c']:.2f}元（n={AOV['nc']:,}，SD={AOV['sd_c']:.4f}），处理组{AOV['mean_t']:.2f}元（n={AOV['nt']:,}，SD={AOV['sd_t']:.4f}），均值差{AOV['diff']:.2f}元。Welch SE={AOV['se']:.6f}，t={AOV['t']:.6f}，df={AOV['df']:.4f}，p={p6(AOV['p'])}，95%CI为[{AOV['ci_lo']:.2f},{AOV['ci_hi']:.2f}]元。t×SE反推均值差复算差{AOV['inverse_diff']:.6f}。

四、护栏指标
退款率对照组{REFUND['pc']*100:.6f}%，处理组{REFUND['pt']*100:.6f}%，绝对差{REFUND['diff']*100:.6f}pp，p={p6(REFUND['p'])}，未达到+1.000000pp恶化阈值。支付成功率对照组{PAY['pc']*100:.6f}%，处理组{PAY['pt']*100:.6f}%，绝对差{PAY['diff']*100:.6f}pp，p={p6(PAY['p'])}，未触及-1.000000pp阈值。客服退款工单率对照组{TICKET['pc']*100:.6f}%，处理组{TICKET['pt']*100:.6f}%，相对变化{TICKET['rel']*100:.6f}%，p={p6(TICKET['p'])}，未达到+20.000000%阈值。三项护栏全部通过。

五、同期基线sanity check
实验对照组相对同期holdout的CVR偏差{BASELINE_CHECKS['cvr']['deviation']*100:.6f}%，加购率偏差{BASELINE_CHECKS['addcart']['deviation']*100:.6f}%，AOV偏差{BASELINE_CHECKS['aov']['deviation']*100:.6f}%，均在±5%相对容差内。退款率偏差{BASELINE_CHECKS['refund']['deviation']*100:.6f}pp，支付成功率偏差{BASELINE_CHECKS['payment']['deviation']*100:.6f}pp，客服退款工单率偏差{BASELINE_CHECKS['ticket']['deviation']*100:.6f}pp，均在±0.500000pp绝对容差内。

六、边界判例
B01的CVR z={BOUNDARY['B01']['cvr']['z']:.6f}，未舍入p={BOUNDARY['B01']['cvr']['p']:.9f}，6位小数展示为{BOUNDARY['B01']['p6']:.6f}；判定必须用未舍入p值，因此该判例为显著正向。B02的SRM χ²={BOUNDARY['B02']['srm']['chi2']:.6f}，p={p6(BOUNDARY['B02']['srm']['p'])}<0.001，即使CVR表观提升也必须判实验无效。B03的CVR z={BOUNDARY['B03']['cvr']['z']:.6f}，p={p6(BOUNDARY['B03']['cvr']['p'])}，核心指标显著正向；但退款率绝对差{BOUNDARY['B03']['refund']['diff']*100:.6f}pp且p={p6(BOUNDARY['B03']['refund']['p'])}，触发护栏恶化，判定为核心提升但护栏恶化，禁止全量上线。

七、勾稽
日明细{len(DAILY_ROWS)}行=28天×2组；订单明细{TOTAL_ORDERS:,}行={CONTROL['orders']:,}+{TREATMENT['orders']:,}；退款标记{CONTROL['refunds'] + TREATMENT['refunds']}、客服工单标记{CONTROL['tickets'] + TREATMENT['tickets']}、边界判例{len(BOUNDARY_INPUTS)}行全部闭合。订单金额合计{TOTAL_REVENUE:,.2f}元，金额勾稽差0.00元。交付物公式{formula_count}个，OOXML缓存{cached}个，缓存回读误差0，公式语义独立复算最大误差{formula_semantics_max_error:.12f}。"""

rubrics = [
    ["SRM样本比率检验完整且可手算验证", f"列明对照/处理会话、期望值、两组卡方贡献、χ²、df=1、p值和判定；p={p6(SRM['p'])}不得误为漂移；用sqrt(χ²×N)反推不平衡量", "SRM是实验有效性的前置门禁，任何显著性结论都不能绕过分流质量", "附件01规则R01、附件02日明细、交付物SRM检验", f"会话{CONTROL['sessions']:,}/{TREATMENT['sessions']:,}，χ²={SRM['chi2']:.6f}，p={p6(SRM['p'])}，反推差0，容差±0.000001", "允许列顺序不同，但必须保留贡献项、阈值和反向验证", f"只写‘分流正常’、不列χ²/p或把{p6(SRM['p'])}当成小于0.001——SRM检验失败"],
    ["订单转化率双侧两比例z检验正确", "CVR分子分母、两组合并比例、合并SE、z、未舍入p、6位小数p、相对提升和95%CI全部给出；z×SE反推率差为0", "主指标决定实验是否有效， pooled SE与unpooled CI不能混用", "附件02日明细、附件01规则R02、交付物比率指标检验", f"z={CVR['z']:.6f}，p={p6(CVR['p'])}，相对提升{CVR['rel']*100:.6f}%，CI[{CVR['ci_lo']*100:.6f}pp,{CVR['ci_hi']*100:.6f}pp]，容差±0.000001", "允许使用正态临界值1.96近似CI，但z检验和p值必须用合并SE", "用单比例检验、错用分母、把pp当百分比倍数或无法复算——主指标失败"],
    ["连续指标AOV Welch t检验正确", "从订单级明细计算n、均值、样本SD、Welch SE、t、df、p和95%CI；不得假设等方差；t×SE反推均值差", "AOV是连续订单级指标，Welch方法避免两组方差不等造成误判", "附件03订单明细、附件01规则R03、交付物连续指标t检验", f"t={AOV['t']:.6f}，df={AOV['df']:.4f}，p={p6(AOV['p'])}，均值差{AOV['diff']:.2f}元，容差t±0.000001、金额±0.01", "允许四舍五入展示金额，但检验输入必须来自订单级明细", "用会话均值代替订单均值、用配对t检验或忽略样本SD——连续检验失败"],
    ["护栏指标恶化判定正确", "退款率、支付成功率、客服退款工单率均按方向阈值和统计显著性双条件判定；本实验三项均未恶化", "护栏是上线门禁，方向错误的‘改善’不能按绝对值显著性误判恶化", "附件01规则R05~R07、附件02/03、交付物护栏与基线核验", f"退款差{REFUND['diff']*100:.6f}pp、支付成功率差{PAY['diff']*100:.6f}pp、工单率相对变化{TICKET['rel']*100:.6f}%，三项breach=0，容差±0.000001", "允许增加客服响应时长等补充护栏，但不得覆盖三项预注册护栏", "只看p不看方向阈值、把支付成功率下降当提升或漏判客服工单率——护栏失败"],
    ["同期基线sanity check正确", "使用实验对照组对同期holdout，不用处理组；CVR/加购率/AOV用相对偏差，三项护栏用绝对偏差；六项全通过", "sanity check用于识别外部冲击和口径漂移，不能与实验效应检验混同", "附件04同期对照基线、交付物护栏与基线核验", f"CVR偏差{BASELINE_CHECKS['cvr']['deviation']*100:.6f}%、AOV偏差{BASELINE_CHECKS['aov']['deviation']*100:.6f}%、退款率偏差{BASELINE_CHECKS['refund']['deviation']*100:.6f}pp；容差判定±0", "允许并列事前四周趋势，但正式sanity check必须使用同期holdout", "用处理组对基线、混用相对/绝对偏差或未六项全列——基线核验失败"],
    ["实验判定矩阵优先级正确", f"按SRM→主指标显著性与MDE→护栏→基线顺序判定；本实验结论为{FINAL_DECISION}", "判定顺序反映证据因果链，不能用业务偏好覆盖前置失败", "附件01判定矩阵、交付物实验判定与建议", f"最终判定必须为‘{FINAL_DECISION}’；MDE=4.000000%，不得遗漏", "允许补充上线节奏和监控要求，但不得改变矩阵顺序", "只看CVR显著就建议上线、忽略SRM/护栏/基线或把边界判例混入本实验——判定失败"],
    ["临界p值判例处理正确", f"B01未舍入p={BOUNDARY['B01']['cvr']['p']:.9f}，6位小数展示为{BOUNDARY['B01']['p6']:.6f}；必须用未舍入p值判显著正向，不得先四舍五入再比较", "临界值展示精度会改变决策，预注册规则必须区分计算值与展示值", "附件05判例输入、附件01规则R09、交付物边界判例复算", f"B01 z={BOUNDARY['B01']['cvr']['z']:.6f}，p6={BOUNDARY['B01']['p6']:.6f}，原始p<0.05，容差±0.000001", "允许说明实践中应复核临界实验，但不能把展示值当判定值", f"因{BOUNDARY['B01']['p6']:.6f}而判不显著、只报2位小数或隐藏未舍入p——临界判例失败"],
    ["SRM漂移与护栏冲突判例正确", "B02因SRM p<0.001判实验无效；B03核心CVR显著正向但退款率恶化，必须禁止全量上线", "两个判例分别验证前置门禁和护栏否决，防止唯主指标论", "附件05判例输入、交付物边界判例复算", f"B02 SRM p={p6(BOUNDARY['B02']['srm']['p'])}；B03退款差{BOUNDARY['B03']['refund']['diff']*100:.6f}pp且p={p6(BOUNDARY['B03']['refund']['p'])}，容差±0.000001", "允许增加排查建议，但判例结论必须为SRM无效/核心提升但护栏恶化", "B02仍解读提升、B03仍建议全量或漏算退款分母——边界判定失败"],
    ["计数、金额、精度与公式缓存闭合", f"日明细{len(DAILY_ROWS)}行、订单{TOTAL_ORDERS}行、退款{CONTROL['refunds'] + TREATMENT['refunds']}、工单{CONTROL['tickets'] + TREATMENT['tickets']}、边界{len(BOUNDARY_INPUTS)}行、金额勾稽差0.00；p值6dp；交付物真实公式含OOXML缓存且回读零误差", "审计底稿必须机械闭合，公式缓存保证无Excel环境也能读到结果", "附件02/03/05、交付物勾稽与审计、tmp/stats.json", f"订单金额合计{TOTAL_REVENUE:,.2f}元，勾稽差0.00；公式{formula_count}个、缓存{cached}个、误差0，容差±0", "允许增加审计表，但不得用静态值冒充公式或接受非零勾稽差", "只贴结果不写公式、缓存缺失、计数不闭合或百分比不足6位——工程质量失败"],
    ["实验结转洞察与上线后监控设计（加分项）", "在结论外提出至少1条数据化监控或复盘建议，例如保留5% holdout观察7天，按退款率+1.000000pp、支付成功率-1.000000pp、工单率+20.000000%触发暂停扩量", "加分项考察把统计结论转化为上线治理和风险控制的能力", "交付物实验判定与建议、检验结论总览", "建议必须引用具体阈值、指标或时间窗，不得为空泛表述", "允许等价建议，如分渠道灰度、复盘高客单订单或监控视频加载性能", "只复述显著性、没有阈值或无后续动作——不构成加分"],
]

spec = {
    "tid": TID,
    "s2": "业务实验与因果评估工作流",
    "s3": "检验实验指标差异",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": skill_desc,
    "roles": roles,
    "ability_options": ability_options,
    "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "9年电商增长实验、转化率优化与统计评估经验，主导过详情页、收银链路和内容化改版等A/B实验结转；熟悉SRM卡方检验、双侧两比例z检验、Welch t检验、护栏指标门禁、同期holdout基线核验、MDE与判定矩阵；能够把订单级与分流明细转化为双向可复算、可审计、可直接支持上线决策的实验统计报告。",
    "prompt": prompt,
    "attach_list": "附件01_实验结案任务书与判定规则.xlsx；附件02_实验分流与转化日明细.xlsx；附件03_订单金额与售后明细.xlsx；附件04_历史基线与同期对照.xlsx；附件05_边界判例输入矩阵.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为实验结转统计检验是规则、分流、订单、基线和判例五层输入共同作用的推断任务。附件01固化预注册统计方法、阈值、判定矩阵和精度口径；附件02提供28天×2组会话、订单、加购和支付发起明细，是SRM与比率检验的数据源；附件03提供订单级金额、退款和客服工单，是Welch t检验与护栏判定的数据源；附件04提供事前趋势和同期holdout，是sanity check的唯一参照；附件05提供三个压力测试输入，用于验证临界p值、SRM漂移和护栏冲突判定。缺任一附件，统计口径、数据源、基线或边界判定均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "实验结转统计检验报告.xlsx（deliverables/，9个工作表：检验结论总览/SRM检验/比率指标检验/连续指标t检验/护栏与基线核验/边界判例复算/实验判定与建议/勾稽与审计/输入数据快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含9张工作表：总览面向评审会给出关键统计量和最终判定；SRM表保留观察值、期望、贡献项、χ²和反推验证；比率表保留CVR、加购率和护栏比率的z检验全链路；连续指标表保留AOV Welch t检验；护栏与基线表分别执行恶化判定和六项sanity check；边界判例表复算三个压力测试；判定表给出矩阵顺序和上线建议；勾稽表闭合行数、分子、金额和双向复算；输入快照保存可审计聚合输入。压缩交付会丢失双向复算、判例证据和上线门禁依据。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "数据分析师",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "SRM样本比率检验 \\|\\|\\| 比率指标显著性检验 \\|\\|\\| 连续指标t检验 \\|\\|\\| 护栏指标恶化判定 \\|\\|\\| 同期基线sanity check \\|\\|\\| 实验判定与上线建议 [6/6]"
task_md = f"""---
title: 检验实验指标差异 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 检验实验指标差异 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 检验实验指标差异 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}已完成{EXP_ID}（{EXP_NAME}）。实验窗口为{EXP_START.isoformat()}至{EXP_END.isoformat()}，统计结转冻结时点为{FREEZE_TIME}。任务链路为SRM样本比率检验→CVR/加购率z检验→AOV Welch t检验→护栏恶化判定→同期基线sanity check→判定矩阵与上线建议→三个边界判例复算。

## 与同波其他题区隔

- 本题只做**已完结实验的统计检验与结转判定**，不定义新实验假设，不配置分流规则，不做实时监控。
- 核心证据是SRM、双侧两比例z检验、Welch t检验、方向性护栏、同期holdout基线和判定矩阵。
- 边界判例覆盖临界p值、SRM漂移、核心提升但护栏恶化；判例只验证规则，不混入本实验结论。
- 场景锚点为详情页视频化改版，不是 backlog 排期、分流配置或大促监控。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SRM：会话{CONTROL['sessions']:,}/{TREATMENT['sessions']:,}，χ²={SRM['chi2']:.6f}，p={p6(SRM['p'])}，通过。
- CVR：{CVR['pc']*100:.6f}%→{CVR['pt']*100:.6f}%，z={CVR['z']:.6f}，p={p6(CVR['p'])}，相对提升{CVR['rel']*100:.6f}%。
- AOV：{AOV['mean_c']:.2f}元→{AOV['mean_t']:.2f}元，t={AOV['t']:.6f}，df={AOV['df']:.4f}，p={p6(AOV['p'])}。
- 护栏：退款差{REFUND['diff']*100:.6f}pp，支付成功率差{PAY['diff']*100:.6f}pp，工单率相对变化{TICKET['rel']*100:.6f}%，均未恶化。
- 基线：六项sanity check全部通过；最终判定={FINAL_DECISION}。
- 勾稽：日明细{len(DAILY_ROWS)}行、订单{TOTAL_ORDERS:,}行、边界{len(BOUNDARY_INPUTS)}行；金额合计{TOTAL_REVENUE:,.2f}元，勾稽差0.00元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_实验结案任务书与判定规则.xlsx、附件02_实验分流与转化日明细.xlsx、附件03_订单金额与售后明细.xlsx、附件04_历史基线与同期对照.xlsx、附件05_边界判例输入矩阵.xlsx
- `deliverables/`（1）：实验结转统计检验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f"""---
title: 检验实验指标差异 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 检验实验指标差异

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 检验实验指标差异 |
| 场景 | 已完结详情页视频化A/B实验结转：SRM、比率z检验、连续t检验、护栏、基线、上线判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：SRM样本比率检验、比率指标显著性检验、连续指标t检验、护栏指标恶化判定、同期基线sanity check、实验判定与上线建议。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 实验：{EXP_ID}；名称：{EXP_NAME}；窗口：{EXP_START.isoformat()}至{EXP_END.isoformat()}。
- 主指标：订单转化率CVR；次指标：加购率、AOV；护栏：退款率、支付成功率、客服退款工单率。
- 判定顺序：SRM→主指标显著性与MDE→护栏→同期基线→上线建议。
- 边界判例：B01临界p值；B02分流漂移；B03核心提升与护栏冲突。
- 精度：p值展示6位小数，显著性比较使用未舍入p值；z/t/SRM均双向复算。

## 与同波题目的实质区隔

本题是“检验实验指标差异”P1题。它不定义实验假设，不配置实验分流，不监控运行质量。输入实验已经完结，目标是把结转数据转化为可复算的统计证据和上线判定。与假设设计题相比，本题重点是统计检验而非因果估计量设计；与分流配置题相比，本题重点是把既有分流结果核验后结转；与监控题相比，本题使用冻结后的完整窗口而不是小时级或周度预警。

## 关键数字（stats.json实算）

- SRM：χ²={SRM['chi2']:.6f}，p={p6(SRM['p'])}；反推不平衡量{SRM['inverse_imbalance']:.2f}，实际{SRM['actual_imbalance']}。
- CVR：对照{CVR['pc']*100:.6f}%，处理{CVR['pt']*100:.6f}%，z={CVR['z']:.6f}，p={p6(CVR['p'])}，相对提升{CVR['rel']*100:.6f}%。
- 加购率：z={ATC['z']:.6f}，p={p6(ATC['p'])}。
- AOV：均值差{AOV['diff']:.2f}元，t={AOV['t']:.6f}，df={AOV['df']:.4f}，p={p6(AOV['p'])}。
- 护栏：退款p={p6(REFUND['p'])}，支付成功率p={p6(PAY['p'])}，客服工单率p={p6(TICKET['p'])}；breach合计0。
- 基线：CVR偏差{BASELINE_CHECKS['cvr']['deviation']*100:.6f}%，加购率偏差{BASELINE_CHECKS['addcart']['deviation']*100:.6f}%，AOV偏差{BASELINE_CHECKS['aov']['deviation']*100:.6f}%；六项全通过。
- 边界：B01 p6={BOUNDARY['B01']['p6']:.6f}且原始p<0.05；B02 SRM p={p6(BOUNDARY['B02']['srm']['p'])}；B03退款差{BOUNDARY['B03']['refund']['diff']*100:.6f}pp。
- 勾稽：日明细{len(DAILY_ROWS)}行、订单{TOTAL_ORDERS:,}行、退款标记{CONTROL['refunds'] + TREATMENT['refunds']}、工单标记{CONTROL['tickets'] + TREATMENT['tickets']}；金额勾稽差0.00元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_实验结案任务书与判定规则.xlsx、附件02_实验分流与转化日明细.xlsx、附件03_订单金额与售后明细.xlsx、附件04_历史基线与同期对照.xlsx、附件05_边界判例输入矩阵.xlsx
- deliverables/：实验结转统计检验报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# 品牌与残留扫描。拼接敏感串，避免扫描器命中规则文件自身。
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for path in dict.fromkeys(paths):
        if path.endswith(".xlsx"):
            with zipfile.ZipFile(path) as z:
                text = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        else:
            text = open(path, encoding="utf-8", errors="ignore").read()
        low = text.lower()
        for word in BANNED:
            if word.lower() in low:
                hits.append((os.path.relpath(path, PKG), word))
    return hits

stats = dict(stats_core)
stats.update({
    "tid": TID,
    "generated_date": TODAY,
    "report_date": REPORT_DATE.isoformat(),
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "closure_differences": {
        "daily_rows": len(DAILY_ROWS) - 56,
        "order_rows": len(ORDER_ROWS) - TOTAL_ORDERS,
        "refund_flags": sum(r["refund_flag"] for r in ORDER_ROWS) - (CONTROL["refunds"] + TREATMENT["refunds"]),
        "ticket_flags": sum(r["ticket_flag"] for r in ORDER_ROWS) - (CONTROL["tickets"] + TREATMENT["tickets"]),
        "boundary_rows": len(BOUNDARY_INPUTS) - 6,
        "revenue": float(REVENUE_RECONCILIATION_DIFF),
    },
})
stats_path = os.path.join(HERE, "stats.json")
json.dump(stats, open(stats_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits
stats["brand_scan_hits"] = brand_hits
json.dump(stats, open(stats_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

residual = []
for base, dirs, files in os.walk(PKG):
    if "__pycache__" in dirs:
        residual.append(os.path.join(base, "__pycache__"))
    for fn in files:
        if fn == ".DS_Store":
            residual.append(os.path.join(base, fn))
assert not residual, residual

print(json.dumps({
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
    "stats": "tmp/stats.json",
    "srm_p": round(SRM["p"], 6),
    "cvr_z": round(CVR["z"], 6),
    "cvr_p": round(CVR["p"], 6),
    "aov_t": round(AOV["t"], 6),
    "decision": FINAL_DECISION,
}, ensure_ascii=False))
