#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037517751832339 发布商品销售价格：棉朵BloomBaby 618/双11 大促调价发布。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037517751832339"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 20)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dec2(x): return D(f"{float(x):.10f}").quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xl_roundup(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_CEILING))

# 决策阈值：全部由附件01固化，并写入交付物总览参数区。
CONSISTENCY_CAP = 0.03       # 同SKU同大促跨渠道最高价/最低价差异上限
PP_HIGH, PP_WATCH = 0.025, 0.015
CUSHION_HIGH, CUSHION_WATCH = 0.015, 0.03
CONSISTENCY_WATCH = 0.015
MARGIN_BUFFER = 0.50         # 发布下限在毛利底线裸价上加0.50元安全垫
MIN_BATCH_PUBLISH_ROWS = 5

CHANNELS = [
    {"name": "天猫旗舰店", "short": "TM", "platform": 0.050, "payment": 0.006, "marketing": 0.030,
     "pp_days": 15, "hist_offset": 0.000, "subsidy_adj": 0.0, "pp_add": 0.0, "unit_add": 35,
     "owner": "天猫运营经理", "pre_factor": 0.990, "release_suffix": "20:00"},
    {"name": "京东自营店", "short": "JD", "platform": 0.060, "payment": 0.006, "marketing": 0.035,
     "pp_days": 30, "hist_offset": -0.005, "subsidy_adj": -1.0, "pp_add": 0.8, "unit_add": 15,
     "owner": "京东运营经理", "pre_factor": 0.980, "release_suffix": "20:30"},
    {"name": "抖音商城", "short": "DY", "platform": 0.045, "payment": 0.006, "marketing": 0.040,
     "pp_days": 15, "hist_offset": 0.005, "subsidy_adj": 1.0, "pp_add": 0.2, "unit_add": 5,
     "owner": "抖音运营经理", "pre_factor": 0.995, "release_suffix": "21:00"},
]
EVENTS = [
    {"name": "618大促", "short": "618", "daily_cap": 0.95, "hist_cap": 1.00,
     "start": date(2026, 6, 1), "end": date(2026, 6, 20), "release_date": "2026-05-29", "unit_add": 20},
    {"name": "双11大促", "short": "D11", "daily_cap": 0.92, "hist_cap": 0.98,
     "start": date(2026, 11, 1), "end": date(2026, 11, 12), "release_date": "2026-10-29", "unit_add": 40},
]
# sku_id, 商品名, 类目, 单位成本, 履约成本, 日常价, 库存, 618目标毛利率, 双11目标毛利率, 历史低价系数, 备货基数
SKU_ROWS = [
    ("BB-MILK-01", "棉朵婴幼儿配方奶粉1段800g", "奶粉", 128.00, 8.50, 259.00, 5200, 0.20, 0.20, 0.82, 260),
    ("BB-MILK-02", "棉朵婴幼儿配方奶粉2段800g", "奶粉", 122.00, 8.50, 249.00, 4800, 0.20, 0.19, 0.86, 240),
    ("BB-DIAP-01", "棉朵超薄纸尿裤M码68片", "纸尿裤", 58.00, 5.20, 129.00, 8600, 0.18, 0.17, 0.88, 420),
    ("BB-DIAP-02", "棉朵拉拉裤L码56片", "纸尿裤", 62.00, 5.40, 139.00, 7600, 0.18, 0.17, 0.89, 380),
    ("BB-WASH-01", "棉朵婴儿洗发沐浴露500ml", "洗护", 22.50, 3.20, 69.00, 9200, 0.16, 0.15, 0.84, 360),
    ("BB-WASH-02", "棉朵婴儿润肤乳200ml", "洗护", 26.80, 3.30, 79.00, 6900, 0.16, 0.15, 0.85, 320),
    ("BB-FEED-01", "棉朵有机米粉初阶225g", "辅食", 18.60, 2.80, 59.00, 7300, 0.17, 0.16, 0.82, 300),
    ("BB-FEED-02", "棉朵果泥混合装6袋", "辅食", 24.40, 3.10, 75.00, 6400, 0.17, 0.16, 0.84, 280),
]
# 申请单填报参数：618商家券/平台补贴/价保计提，双11商家券/平台补贴/价保计提。
PROMO_INPUT = {
    "BB-MILK-01": (12, 8, 1.8, 15, 10, 2.6), "BB-MILK-02": (12, 8, 1.8, 15, 10, 2.6),
    "BB-DIAP-01": (8, 5, 1.0, 10, 6, 1.5), "BB-DIAP-02": (8, 5, 1.0, 10, 6, 1.5),
    "BB-WASH-01": (4, 2, 0.5, 5, 3, 0.8), "BB-WASH-02": (4, 2, 0.5, 5, 3, 0.8),
    "BB-FEED-01": (3, 2, 0.4, 4, 3, 0.7), "BB-FEED-02": (3, 2, 0.4, 4, 3, 0.7),
}
BASE_RATIO_618 = {"BB-MILK-01": 0.84, "BB-MILK-02": 0.81, "BB-DIAP-01": 0.82, "BB-DIAP-02": 0.78,
                  "BB-WASH-01": 0.75, "BB-WASH-02": 0.76, "BB-FEED-01": 0.56, "BB-FEED-02": 0.74}
BASE_RATIO_D11 = {"BB-MILK-01": 0.81, "BB-MILK-02": 0.78, "BB-DIAP-01": 0.79, "BB-DIAP-02": 0.77,
                  "BB-WASH-01": 0.72, "BB-WASH-02": 0.73, "BB-FEED-01": 0.53, "BB-FEED-02": 0.71}
CHANNEL_RATIO_MOD = {"天猫旗舰店": 0.000, "京东自营店": -0.002, "抖音商城": 0.002}
RATIO_OVERRIDES = {
    ("BB-FEED-01", "618大促"): {"天猫旗舰店": -0.015, "京东自营店": 0.005, "抖音商城": 0.018},
    ("BB-FEED-01", "双11大促"): {"天猫旗舰店": -0.015, "京东自营店": 0.005, "抖音商城": 0.018},
    ("BB-WASH-02", "双11大促"): {"天猫旗舰店": -0.015, "京东自营店": 0.000, "抖音商城": 0.018},
}

# ---------- 数据模型与实算 ----------
ROWS = []
for s_idx, sr in enumerate(SKU_ROWS):
    sku, name, cat, cost, fulfill, daily, inventory, tm6, tm11, hist_factor, unit_base = sr
    for e_idx, ev in enumerate(EVENTS):
        coupon6, sub6, pp6, coupon11, sub11, pp11 = PROMO_INPUT[sku]
        coupon0, sub0, pp0 = (coupon6, sub6, pp6) if e_idx == 0 else (coupon11, sub11, pp11)
        target = tm6 if e_idx == 0 else tm11
        base_ratio = (BASE_RATIO_618 if e_idx == 0 else BASE_RATIO_D11)[sku]
        group_rows = []
        for c_idx, ch in enumerate(CHANNELS):
            coupon = float(coupon0)
            subsidy = float(sub0 + ch["subsidy_adj"])
            pp_acc = float(pp0 + ch["pp_add"])
            hist_low = float(money(D(daily) * (D(hist_factor) + D(ch["hist_offset"]))))
            ratio = base_ratio + CHANNEL_RATIO_MOD[ch["name"]] + RATIO_OVERRIDES.get((sku, ev["name"]), {}).get(ch["name"], 0.0)
            proposed = float(money(D(daily) * D(str(ratio))))
            pre_price = float(money(D(daily) * D(str(ch["pre_factor"]))))
            planned = int(unit_base + ev["unit_add"] + ch["unit_add"] + ((s_idx * 7 + e_idx * 11 + c_idx * 13) % 23))
            batch_id = f"B{ev['short']}-{ch['short']}"
            release_time = f"{ev['release_date']} {ch['release_suffix']}"
            key = f"{sku}|{ev['name']}|{ch['name']}"
            pf, pay, mk = float(ch["platform"]), float(ch["payment"]), float(ch["marketing"])
            fee = sum((pf, pay, mk), 0.0)
            numerator = float(cost) + float(fulfill) + coupon + pp_acc - subsidy
            denominator = max(1.0 - fee - float(target), 0.01)
            floor_raw = xl_roundup(numerator / denominator, 2)
            floor_price = floor_raw + MARGIN_BUFFER
            cap_price = xl_round(min(float(daily) * float(ev["daily_cap"]), hist_low * float(ev["hist_cap"])), 2)
            conflict = floor_price > cap_price
            final_price = cap_price if conflict else min(max(proposed, floor_price), cap_price)
            adjustment = "未修正" if final_price == proposed else ("上调修正" if final_price > proposed else "下调修正")
            def margin_at(price):
                return xl_round(price - coupon + subsidy - pp_acc - float(cost) - float(fulfill) - price * fee, 2)
            margin_amt = margin_at(final_price)
            margin_rate = margin_amt / max(final_price, 1.0)
            prop_margin_amt = margin_at(proposed)
            prop_margin_rate = prop_margin_amt / max(proposed, 1.0)
            row = dict(idx=len(ROWS), key=key, sku=sku, name=name, category=cat, event=ev["name"], channel=ch["name"],
                       cost=float(cost), fulfillment=float(fulfill), daily=float(daily), inventory=int(inventory),
                       historical_low=hist_low, pre_price=pre_price, proposed=proposed, coupon=coupon,
                       subsidy=subsidy, pp_acc=pp_acc, planned_units=planned, target=float(target),
                       platform=pf, payment=pay, marketing=mk, fee=fee, daily_cap=float(ev["daily_cap"]),
                       hist_cap=float(ev["hist_cap"]), batch_id=batch_id, release_time=release_time,
                       pp_days=int(ch["pp_days"]), owner=ch["owner"], event_start=ev["start"], event_end=ev["end"],
                       floor_raw=floor_raw, floor=floor_price, cap=cap_price, conflict=conflict,
                       final=final_price, adjustment=adjustment, margin_amt=margin_amt, margin_rate=margin_rate,
                       prop_margin_amt=prop_margin_amt, prop_margin_rate=prop_margin_rate,
                       floor_cap_gap=floor_price - cap_price, group=(s_idx, e_idx))
            group_rows.append(row)
        gmin = min(g["final"] for g in group_rows)
        gmax = max(g["final"] for g in group_rows)
        consistency = (gmax - gmin) / max(gmin, 1.0)
        for g in group_rows:
            g["group_min"], g["group_max"], g["consistency"] = gmin, gmax, consistency
            g["consistency_result"] = "通过" if consistency <= CONSISTENCY_CAP else "不一致"
            if g["conflict"] or g["consistency_result"] == "不一致" or g["margin_rate"] < g["target"]:
                decision = "暂缓发布"
            elif g["adjustment"] == "未修正":
                decision = "直接发布"
            else:
                decision = "修正发布"
            g["decision"] = decision
            cushion = g["margin_rate"] - g["target"]
            pp_ratio = g["pp_acc"] / max(g["final"], 1.0)
            g["cushion"], g["pp_ratio"] = cushion, pp_ratio
            if decision == "暂缓发布":
                risk = "不发布"
            elif pp_ratio > PP_HIGH or cushion < CUSHION_HIGH or g["adjustment"] != "未修正":
                risk = "高"
            elif pp_ratio > PP_WATCH or cushion < CUSHION_WATCH or consistency > CONSISTENCY_WATCH:
                risk = "中"
            else:
                risk = "低"
            g["risk"] = risk
            g["release_units"] = 0 if decision == "暂缓发布" else g["planned_units"]
            g["gmv"] = xl_round(g["final"] * g["release_units"], 2)
            g["margin_total"] = xl_round(g["margin_amt"] * g["release_units"], 2)
            g["pp_exposure"] = xl_round(g["pp_acc"] * g["release_units"], 2)
            if decision == "暂缓发布":
                trigger = "不发布；重定价复核通过前不进入批次"
                action = "保留发布前价格，退回定价经理重新测算"
                deadline = "下一批次T-2日"
            elif risk == "高":
                trigger = "毛利率低于目标或价保赔付占比超2.5%即触发"
                action = "30分钟内恢复发布前价格并冻结批次追加"
                deadline = "触发后30分钟"
            elif risk == "中":
                trigger = "价保赔付占比超1.5%或毛利安全垫低于3个百分点"
                action = "2小时内评估价差与赔付，必要时恢复发布前价格"
                deadline = "触发后2小时"
            else:
                trigger = "平台价格异常、跨渠道价差扩大或库存异常"
                action = "按批次预案常规巡检，异常时恢复发布前价格"
                deadline = "触发后4小时"
            g["rollback_trigger"], g["rollback_action"], g["rollback_deadline"] = trigger, action, deadline
            ROWS.append(g)

# 聚合与计数闭合。
for _i, _r in enumerate(ROWS):
    _r["idx"] = _i
DECISION_CNT = Counter(r["decision"] for r in ROWS)
ADJ_CNT = Counter(r["adjustment"] for r in ROWS)
RISK_CNT = Counter(r["risk"] for r in ROWS)
CONSISTENCY_FAIL_ROWS = sum(1 for r in ROWS if r["consistency_result"] == "不一致")
GROUP_COUNT = len(ROWS) // 3
CONSISTENCY_FAIL_GROUPS = sum(1 for i in range(0, len(ROWS), 3) if ROWS[i]["consistency_result"] == "不一致")
PROPOSAL_CAP_VIOL = sum(1 for r in ROWS if r["proposed"] > r["cap"])
PROPOSAL_MARGIN_VIOL = sum(1 for r in ROWS if r["prop_margin_rate"] < r["target"])
CONFLICT_COUNT = sum(1 for r in ROWS if r["conflict"])
PLANNED_UNITS = sum(r["planned_units"] for r in ROWS)
RELEASED_UNITS = sum(r["release_units"] for r in ROWS)
GMV_TOTAL = sum((dec2(r["gmv"]) for r in ROWS), D("0.00"))
MARGIN_TOTAL = sum((dec2(r["margin_total"]) for r in ROWS), D("0.00"))
PP_TOTAL = sum((dec2(r["pp_exposure"]) for r in ROWS), D("0.00"))
WEIGHTED_MARGIN = float(MARGIN_TOTAL / GMV_TOTAL)
BATCHES = []
for ev in EVENTS:
    for ch in CHANNELS:
        bid = f"B{ev['short']}-{ch['short']}"
        rows = [r for r in ROWS if r["batch_id"] == bid]
        b = dict(batch_id=bid, event=ev["name"], channel=ch["name"], release_time=rows[0]["release_time"], owner=ch["owner"],
                 count=len(rows), direct=sum(1 for r in rows if r["decision"] == "直接发布"),
                 corrected=sum(1 for r in rows if r["decision"] == "修正发布"), hold=sum(1 for r in rows if r["decision"] == "暂缓发布"),
                 planned=sum(r["planned_units"] for r in rows), released=sum(r["release_units"] for r in rows),
                 gmv=sum((dec2(r["gmv"]) for r in rows), D("0.00")),
                 margin=sum((dec2(r["margin_total"]) for r in rows), D("0.00")),
                 pp=sum((dec2(r["pp_exposure"]) for r in rows), D("0.00")),
                 high=sum(1 for r in rows if r["risk"] == "高"), medium=sum(1 for r in rows if r["risk"] == "中"),
                 low=sum(1 for r in rows if r["risk"] == "低"))
        b["publish_rows"] = b["direct"] + b["corrected"]
        b["coverage"] = b["publish_rows"] / b["count"]
        b["action"] = "全量发布" if b["hold"] == 0 else ("部分发布" if b["publish_rows"] >= MIN_BATCH_PUBLISH_ROWS else "暂停批次")
        b["rollback_level"] = "一级盯防" if b["high"] else ("二级盯防" if b["medium"] else "常规监控")
        BATCHES.append(b)
BATCH_ACTION_CNT = Counter(b["action"] for b in BATCHES)
# 结构性断言与勾稽：所有计数闭合，金额勾稽差为0。
assert len(SKU_ROWS) == 8 and len(EVENTS) == 2 and len(CHANNELS) == 3
assert len(ROWS) == len(SKU_ROWS) * len(EVENTS) * len(CHANNELS) == 48
assert GROUP_COUNT == 16 and len(BATCHES) == 6
assert sum(DECISION_CNT.values()) == 48 and sum(ADJ_CNT.values()) == 48 and sum(RISK_CNT.values()) == 48
assert CONSISTENCY_FAIL_ROWS == CONSISTENCY_FAIL_GROUPS * 3
assert sum(b["count"] for b in BATCHES) == 48
assert sum(b["planned"] for b in BATCHES) == PLANNED_UNITS
assert sum(b["released"] for b in BATCHES) == RELEASED_UNITS
assert sum((b["gmv"] for b in BATCHES), D("0.00")) == GMV_TOTAL
assert sum((b["margin"] for b in BATCHES), D("0.00")) == MARGIN_TOTAL
assert sum((b["pp"] for b in BATCHES), D("0.00")) == PP_TOTAL
for sku in SKU_ROWS:
    used = sum(r["planned_units"] for r in ROWS if r["sku"] == sku[0])
    assert used <= sku[6], (sku[0], used, sku[6])
for r in ROWS:
    assert r["floor"] > 0 and r["cap"] > 0 and r["final"] > 0
    assert abs(r["consistency"] - CONSISTENCY_CAP) > 0.0005
    assert abs((r["margin_rate"] - r["target"])) > 0.00001
print("rows=", len(ROWS), "groups=", GROUP_COUNT, "batches=", len(BATCHES))
print("decisions=", dict(DECISION_CNT), "adjustments=", dict(ADJ_CNT), "risks=", dict(RISK_CNT))
print("violations cap/margin/conflict/consistency=", PROPOSAL_CAP_VIOL, PROPOSAL_MARGIN_VIOL, CONFLICT_COUNT, CONSISTENCY_FAIL_ROWS)
print("units=", PLANNED_UNITS, RELEASED_UNITS, "gmv=", GMV_TOTAL, "margin=", MARGIN_TOTAL, "pp=", PP_TOTAL)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '#,##0.00', '0.000000%', '#,##0', '0.000000'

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
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]
def xmatch(value, criteria):
    if isinstance(criteria, str):
        for op in ("<=", ">=", "<>", "<", ">", "="):
            if criteria.startswith(op) and len(criteria) > len(op):
                raw = criteria[len(op):]
                try:
                    bound = float(raw)
                except ValueError:
                    break
                vv = float(value)
                return {"<=": vv <= bound, ">=": vv >= bound, "<>": vv != bound,
                        "<": vv < bound, ">": vv > bound, "=": vv == bound}[op]
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if xmatch(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xmatch(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if xmatch(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xmatch(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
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
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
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
            try:
                value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            except Exception as exc:
                raise RuntimeError(f"dependency {sheet}!{address}: {raw} :: {exc}") from exc
            cache[key] = value; return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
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
           'IFERROR': lambda value, fallback: value, 'AND': lambda *args: all(flatten(args)),
           'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round, 'ROUNDUP': xl_roundup,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        try:
            got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        except Exception as exc:
            raise RuntimeError(f"formula eval failed at {sheet}!{coord}: {formula} :: {exc}") from exc
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-9:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error, len(formulas)
def validate_cached_file(path):
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    formulas = [(ws.title, c.coordinate) for ws in wbf for row in ws for c in row if c.data_type == 'f']
    errors = []; max_error = 0.0
    for sheet, coord in formulas:
        expected = EXPECT[(sheet, coord)]; got = wbv[sheet][coord].value
        if isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got))
            continue
        if got is None:
            errors.append((sheet, coord, expected, got)); continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-9:
            errors.append((sheet, coord, expected, got))
    assert not errors, errors[:10]
    return max_error, len(formulas)

# ---------- attachments ----------
ATT_FILES = [
    "附件01_大促调价任务书与口径规则.xlsx",
    "附件02_商品成本与库存台账.xlsx",
    "附件03_大促促销定价申请单.xlsx",
    "附件04_平台价格规则与价保台账.xlsx",
    "附件05_发布批次与回滚规则矩阵.xlsx",
]
DELIVERABLE_FILE = "大促销售价格批量发布报告.xlsx"

# 附件01：任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "调价任务书", f"{ENTITY} · 618/双11大促调价发布任务书", ["项目", "内容"], [
    ["调价主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["调价对象", "8个在售核心SKU×2场大促×3个线上渠道，共48个价格方案行"],
    ["大促场次", "618大促（2026-06-01至2026-06-20）；双11大促（2026-11-01至2026-11-12）"],
    ["渠道范围", "天猫旗舰店、京东自营店、抖音商城"],
    ["任务链路", "目标毛利底线测算→促销定价方案制定→平台价格规则与价保核验→批量发布与回滚预案输出"],
    ["输出文件", DELIVERABLE_FILE],
    ["场景区隔", "本题处理在售商品大促调价发布；不处理新品上市定价、新品价格建档或首发价审批"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 110])
sheet_table(wb, "毛利核算口径", f"{ENTITY} · 大促目标毛利底线核算口径", ["口径项", "规则", "说明"], [
    ["费率合计", "平台扣点率+支付费率+营销分摊率", "按渠道读取附件04，支付与营销均按标价口径计提"],
    ["单位毛利额", "发布价-商家券+平台补贴-价保计提-单位成本-履约成本-发布价×费率合计", "价保计提按销售单位预提"],
    ["单位毛利率", "单位毛利额/发布价", "发布价为分母；分母为0时按1防除零"],
    ["毛利底线裸价", "(单位成本+履约成本+商家券+价保计提-平台补贴)/(1-费率合计-目标毛利率)，向上保留2位", "不满足目标毛利率的价格不得直接发布"],
    ["发布下限价格", "毛利底线裸价+0.50元", "0.50元为发布安全垫，避免临界价发布后毛利贴线"],
    ["申请价修正", "低于发布下限则上调至发布下限；高于促销价格上限则下调至上限", "修正价保留2位小数"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "比率保留6位小数"],
], [22, 76, 70])
sheet_table(wb, "发布决策口径", f"{ENTITY} · 大促发布决策与回滚口径", ["项目", "阈值/规则", "处置"], [
    ["促销价格上限", "min(日常价×大促日常价上限系数,历史最低价×大促历史价上限系数)", "申请价超上限不得直接发布"],
    ["规则冲突", "发布下限价格>促销价格上限", "该行暂缓发布并退回重算"],
    ["跨渠道一致性", "同SKU同大促三渠道（最高发布价-最低发布价）/最低发布价≤3.000000%", "不一致则该组三渠道均暂缓发布"],
    ["发布决策", "无冲突、毛利达标且未修正→直接发布；无冲突、毛利达标且发生修正→修正发布；其余→暂缓发布", "三类互斥，合计必须等于48"],
    ["价保高风险线", "价保计提/最终发布价>2.500000%", "回滚风险升为高"],
    ["价保关注线", "价保计提/最终发布价>1.500000%", "回滚风险至少为中"],
    ["毛利高险线", "最终毛利率-目标毛利率<1.500000个百分点", "回滚风险升为高"],
    ["毛利关注线", "最终毛利率-目标毛利率<3.000000个百分点", "回滚风险至少为中"],
    ["批次动作", "暂缓行=0→全量发布；可发布行≥5→部分发布；否则暂停批次", "批次=大促×渠道，共6个"],
    ["回滚原则", "恢复至发布前价格快照；高风险30分钟、中风险2小时、低风险4小时内处置", "回滚不删除价格证据链"],
], [22, 82, 58])
wb.save(os.path.join(ATT, ATT_FILES[0]))

# 附件02：商品成本与库存台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
sku_rows = [[s[0], s[1], s[2], f2(s[3]), f2(s[4]), f2(s[5]), int(s[6]), s[7], s[8], s[9], int(s[10])] for s in SKU_ROWS]
sheet_table(wb, "商品主数据", f"{ENTITY} · 大促调价商品成本与库存台账",
    ["SKU", "商品名称", "类目", "单位成本", "履约成本", "日常价", "可售库存", "618目标毛利率", "双11目标毛利率", "历史低价系数", "备货基数"],
    sku_rows, [16, 34, 12, 12, 12, 12, 12, 14, 14, 14, 12],
    {4: NUM2, 5: NUM2, 6: NUM2, 7: INT, 8: PCT6, 9: PCT6, 10: INTG, 11: INT},
    ["单位成本与履约成本单位为元/件；目标毛利率为大促底线，不代表新品首发毛利目标。"])
sheet_table(wb, "商品口径说明", f"{ENTITY} · 商品主数据口径", ["字段", "说明"], [
    ["SKU", "在售商品唯一编码；8个SKU均已在线销售，不属于新品建档"],
    ["单位成本", "采购与生产成本口径，含税元/件"],
    ["履约成本", "仓配、包材与末端履约分摊，元/件"],
    ["日常价", "大促前渠道标价基准，元/件"],
    ["可售库存", "大促备货前可售库存，件"],
    ["目标毛利率", "按大促场次区分；双11允许部分类目低于618"],
    ["历史低价系数", "商品近180天历史最低价相对日常价的基准系数；渠道偏移见附件04"],
    ["备货基数", "生成各渠道计划备货件数的输入基数，不是销量预测结果"],
], [22, 110])
sheet_table(wb, "类目管理要求", f"{ENTITY} · 类目大促调价管理要求", ["类目", "管理要求", "价保关注"], [
    ["奶粉", "价格波动敏感，优先保毛利与平台价格秩序", "重点监控30天价保渠道"],
    ["纸尿裤", "高频复购品，大促价格需保持跨渠道一致", "关注囤货订单价保"],
    ["洗护", "可作引流品，但不得低于目标毛利底线", "关注套装拆单价差"],
    ["辅食", "引流属性强，跨渠道价差需提前复核", "关注低价订单集中赔付"],
], [14, 76, 52])
wb.save(os.path.join(ATT, ATT_FILES[1]))

# 附件03：大促促销定价申请单
wb = openpyxl.Workbook(); wb.remove(wb.active)
apply_rows = []
for r in ROWS:
    apply_rows.append([r["key"], r["sku"], r["name"], r["event"], r["channel"], f2(r["proposed"]), f2(r["coupon"]),
                       f2(r["subsidy"]), f2(r["pp_acc"]), int(r["planned_units"]), f2(r["pre_price"]), r["owner"],
                       "2026-05-20" if r["event"] == "618大促" else "2026-10-20"])
sheet_table(wb, "定价申请明细", f"{ENTITY} · 618/双11大促促销定价申请单",
    ["价格键", "SKU", "商品名称", "大促", "渠道", "申请价", "商家券", "平台补贴", "价保计提", "计划备货件数", "发布前价格", "申请人", "申请日期"],
    apply_rows, [38, 16, 32, 12, 14, 12, 10, 10, 10, 14, 12, 16, 14],
    {6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: INT, 11: NUM2},
    ["申请价为运营填报价格，尚未经过毛利底线、平台价格规则与跨渠道一致性核验。"])
sheet_table(wb, "填报口径", f"{ENTITY} · 定价申请填报口径", ["字段", "口径", "说明"], [
    ["价格键", "SKU|大促|渠道", "48行唯一键；不得合并渠道"],
    ["申请价", "运营拟发布的大促标价，元/件", "不是最终发布价"],
    ["商家券", "消费者使用商家券后单件让利，元/件", "由商家承担"],
    ["平台补贴", "平台活动补贴单件金额，元/件", "作为收入加项"],
    ["价保计提", "按价保订单暴露测算的单件预提，元/件", "作为成本减项"],
    ["计划备货件数", "该价格行计划覆盖库存，件", "不得超过SKU可售库存"],
    ["发布前价格", "价格发布前线上有效价快照，元/件", "回滚目标价"],
], [20, 62, 70])
wb.save(os.path.join(ATT, ATT_FILES[2]))

# 附件04：平台价格规则与价保台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
ch_rows = [[c["name"], c["platform"], c["payment"], c["marketing"], c["pp_days"], c["hist_offset"], c["subsidy_adj"], c["pp_add"], c["owner"]] for c in CHANNELS]
sheet_table(wb, "渠道费率价保", f"{ENTITY} · 渠道费率与价保参数",
    ["渠道", "平台扣点率", "支付费率", "营销分摊率", "价保天数", "历史低价偏移", "平台补贴调整", "价保计提调整", "渠道负责人"],
    ch_rows, [14, 12, 12, 12, 12, 14, 14, 14, 16],
    {2: PCT6, 3: PCT6, 4: PCT6, 5: INT, 6: INTG, 7: NUM2, 8: NUM2})
event_rows = [[e["name"], e["start"], e["end"], e["daily_cap"], e["hist_cap"], e["release_date"]] for e in EVENTS]
sheet_table(wb, "大促价格规则", f"{ENTITY} · 大促价格上限规则", ["大促", "开始日", "结束日", "日常价上限系数", "历史价上限系数", "批次发布日期"],
    event_rows, [14, 14, 14, 16, 16, 16], {2: "yyyy-mm-dd", 3: "yyyy-mm-dd", 4: INTG, 5: INTG},
    ["促销价格上限=min(日常价×日常价上限系数,历史最低价×历史价上限系数)。"])
hist_rows = []
seen_hist = set()
for r in ROWS:
    k = (r["sku"], r["channel"])
    if k in seen_hist:
        continue
    seen_hist.add(k)
    hist_rows.append([f'{r["sku"]}|{r["channel"]}', r["sku"], r["name"], r["channel"], f2(r["daily"]), f2(r["historical_low"]), "近180天"])
sheet_table(wb, "历史价格台账", f"{ENTITY} · SKU×渠道历史最低价台账",
    ["历史键", "SKU", "商品名称", "渠道", "日常价", "近180天历史最低价", "观察窗口"],
    hist_rows, [32, 16, 32, 14, 12, 18, 14], {5: NUM2, 6: NUM2},
    ["历史最低价为输入事实；大促上限系数按场次作用于该值。"])
sheet_table(wb, "价保口径", f"{ENTITY} · 价保计提核验口径", ["项目", "规则", "说明"], [
    ["价保天数", "天猫15天、京东30天、抖音15天", "京东价保暴露期最长"],
    ["价保计提", "申请单单件预提金额", "作为单位毛利扣减项"],
    ["价保占比", "价保计提/最终发布价", ">1.5%关注，>2.5%高风险"],
    ["赔付触发", "发布后价保赔付率超阈值或价差异常扩大", "触发批次回滚评估"],
], [18, 64, 70])
wb.save(os.path.join(ATT, ATT_FILES[3]))

# 附件05：发布批次与回滚规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
batch_input = []
for b in BATCHES:
    batch_input.append([b["batch_id"], b["event"], b["channel"], b["release_time"], b["owner"], "定价经理", "价格管理员", "T-1日18:00"])
sheet_table(wb, "发布批次日历", f"{ENTITY} · 大促销售价格发布批次日历",
    ["批次ID", "大促", "渠道", "计划发布时点", "渠道负责人", "定价复核人", "发布操作人", "截单时间"],
    batch_input, [14, 12, 14, 20, 16, 16, 16, 16],
    notes=["每个批次覆盖8个SKU价格行；实际可发布行数由交付物按核验结果计算。"])
sheet_table(wb, "回滚触发矩阵", f"{ENTITY} · 大促价格回滚触发矩阵", ["风险等级", "触发条件", "回滚动作", "时限", "责任岗位"], [
    ["高", "毛利率低于目标、价保计提占比>2.5%、或发布价经历系统修正", "30分钟内恢复发布前价格并冻结批次追加", "30分钟", "渠道负责人+定价经理"],
    ["中", "价保计提占比>1.5%、毛利安全垫<3个百分点、或跨渠道价差>1.5%", "2小时内评估赔付与价差，必要时回滚", "2小时", "渠道运营经理"],
    ["低", "平台价格异常、跨渠道价差扩大、库存异常", "常规巡检，异常时恢复发布前价格", "4小时", "价格管理员"],
    ["不发布", "规则冲突、毛利不达标或跨渠道不一致", "不进入批次，退回重新测算", "下一批次T-2日", "定价经理"],
], [12, 74, 62, 18, 24])
sheet_table(wb, "发布核验矩阵", f"{ENTITY} · 批量发布核验矩阵", ["核验域", "通过条件", "失败处置"], [
    ["毛利底线", "最终毛利率≥目标毛利率", "低于底线不得发布"],
    ["价格上限", "最终发布价≤促销价格上限", "超上限须下调或暂缓"],
    ["规则冲突", "发布下限≤促销上限", "冲突行暂缓"],
    ["跨渠道一致性", "同SKU同大促三渠道价差率≤3.000000%", "不一致组三渠道暂缓"],
    ["批次闭合", "直接发布+修正发布+暂缓发布=8行/批次", "计数不闭合不得发布"],
    ["回滚准备", "每个可发布行均有发布前价格快照", "缺快照不得发布"],
], [20, 74, 54])
wb.save(os.path.join(ATT, ATT_FILES[4]))
print("attachments saved", len(ATT_FILES))

# ---------- deliverable ----------
def xsum_rows(key, rows=None):
    return sum((float(r[key]) for r in (rows or ROWS)), 0.0)
def money_sum_rows(key, rows=None):
    return xl_round(sum((float(r[key]) for r in (rows or ROWS)), 0.0), 2)
def batch_rows(bid):
    return [r for r in ROWS if r["batch_id"] == bid]
def bxsum(bid, key):
    return sum((float(r[key]) for r in batch_rows(bid)), 0.0)

TOTAL_GMV_X = xsum_rows("gmv")
TOTAL_MARGIN_X = xsum_rows("margin_total")
TOTAL_PP_X = xsum_rows("pp_exposure")
WEIGHTED_MARGIN_X = TOTAL_MARGIN_X / max(TOTAL_GMV_X, 1.0)
RELEASE_COVERAGE_X = RELEASED_UNITS / max(PLANNED_UNITS, 1)

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "发布决策总览"
ws.cell(1, 1, f"{ENTITY} · 618/双11大促销售价格批量发布报告").font = TF; ws.merge_cells("A1:C1")
params = [
    (3, "报告基准日", REPORT_DATE, "yyyy-mm-dd"), (4, "价格方案行数", 48, INT),
    (5, "跨渠道一致性上限", CONSISTENCY_CAP, PCT6), (6, "价保高风险线", PP_HIGH, PCT6),
    (7, "价保关注线", PP_WATCH, PCT6), (8, "毛利高险安全垫", CUSHION_HIGH, PCT6),
    (9, "毛利关注安全垫", CUSHION_WATCH, PCT6), (10, "一致性关注线", CONSISTENCY_WATCH, PCT6),
    (11, "发布下限安全垫", MARGIN_BUFFER, NUM2), (12, "批次最少发布行数", MIN_BATCH_PUBLISH_ROWS, INT),
    (13, "金额小数位", 2, INT), (14, "比率小数位", 6, INT),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1):
    put(ws, 17, j, h, bold=True, fill=HDR)
DTL = "'定价方案明细'"; BOT = "'毛利底线测算'"; BAT = "'批量发布计划'"; SNAP = "'底稿快照'"
overview = [
    ("调价SKU数", (f"=COUNTA({SNAP}!$A$7:$A$14)", 8), "8个在售SKU"),
    ("价格方案行数", (f"=COUNTA({DTL}!$A$4:$A$51)", 48), "8SKU×2大促×3渠道"),
    ("大促场次", (f"=COUNTA({SNAP}!$A$24:$A$25)", 2), "618+双11"),
    ("发布渠道数", (f"=COUNTA({SNAP}!$A$18:$A$20)", 3), "天猫/京东/抖音"),
    ("发布批次数", (f"=COUNTA({BAT}!$A$4:$A$9)", 6), "2大促×3渠道"),
    ("直接发布行数", (f'=COUNTIF({DTL}!$T$4:$T$51,"直接发布")', DECISION_CNT["直接发布"]), "未修正且全部核验通过"),
    ("修正发布行数", (f'=COUNTIF({DTL}!$T$4:$T$51,"修正发布")', DECISION_CNT["修正发布"]), "系统修正后达标"),
    ("暂缓发布行数", (f'=COUNTIF({DTL}!$T$4:$T$51,"暂缓发布")', DECISION_CNT["暂缓发布"]), "冲突/不一致/毛利不达标"),
    ("发布决策合计", (f"=SUM(B23:B25)", 48), "三类互斥闭合"),
    ("申请价超上限行数", (f'=COUNTIF({BOT}!$AB$4:$AB$51,"超上限")', PROPOSAL_CAP_VIOL), "平台价格规则核验"),
    ("申请价低于底线行数", (f'=COUNTIF({BOT}!$AC$4:$AC$51,"低于底线")', PROPOSAL_MARGIN_VIOL), "目标毛利底线核验"),
    ("规则冲突行数", (f'=COUNTIF({BOT}!$AA$4:$AA$51,"冲突")', CONFLICT_COUNT), "发布下限高于促销上限"),
    ("跨渠道不一致行数", (f'=COUNTIF({DTL}!$S$4:$S$51,"不一致")', CONSISTENCY_FAIL_ROWS), "同组三渠道联动"),
    ("跨渠道不一致组数", (f"=B30/3", CONSISTENCY_FAIL_GROUPS), "每组3渠道"),
    ("计划备货件数", (f"=SUM({DTL}!$U$4:$U$51)", PLANNED_UNITS), "申请单汇总"),
    ("发布覆盖件数", (f"=SUM({DTL}!$V$4:$V$51)", RELEASED_UNITS), "暂缓行覆盖=0"),
    ("发布覆盖率", (f"=SUM({DTL}!$V$4:$V$51)/MAX(SUM({DTL}!$U$4:$U$51),1)", RELEASE_COVERAGE_X), "件数口径"),
    ("预期GMV", (f"=SUM({DTL}!$W$4:$W$51)", TOTAL_GMV_X), "发布价×覆盖件数"),
    ("预期毛利额", (f"=SUM({DTL}!$X$4:$X$51)", TOTAL_MARGIN_X), "单位毛利×覆盖件数"),
    ("加权毛利率", (f"=SUM({DTL}!$X$4:$X$51)/MAX(SUM({DTL}!$W$4:$W$51),1)", WEIGHTED_MARGIN_X), "毛利额/GMV"),
    ("价保风险敞口", (f"=SUM({DTL}!$Y$4:$Y$51)", TOTAL_PP_X), "价保计提×覆盖件数"),
    ("高风险行数", (f'=COUNTIF({DTL}!$AA$4:$AA$51,"高")', RISK_CNT["高"]), "回滚一级盯防"),
    ("中风险行数", (f'=COUNTIF({DTL}!$AA$4:$AA$51,"中")', RISK_CNT["中"]), "回滚二级盯防"),
    ("低风险行数", (f'=COUNTIF({DTL}!$AA$4:$AA$51,"低")', RISK_CNT["低"]), "常规监控"),
    ("不发布行数", (f'=COUNTIF({DTL}!$AA$4:$AA$51,"不发布")', RISK_CNT["不发布"]), "暂缓行"),
    ("部分发布批次数", (f'=COUNTIF({BAT}!$T$4:$T$9,"部分发布")', BATCH_ACTION_CNT["部分发布"]), "批次动作"),
    ("金额勾稽差", (f"=ROUND(SUM({DTL}!$X$4:$X$51)-SUM({BAT}!$O$4:$O$9),2)", 0.0), "明细=批次，必须为0"),
]
for i, row in enumerate(overview, 18):
    label, fv, note = row
    put(ws, i, 1, label)
    fmt = PCT6 if "率" in label and label not in ("价格方案行数",) else (NUM2 if label in ("预期GMV", "预期毛利额", "价保风险敞口", "金额勾稽差") else INT)
    put(ws, i, 2, fv, fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [24, 20, 56]); wrap_all(ws, 1)

# 毛利底线测算
ws = wb.create_sheet("毛利底线测算")
bh = ["价格键", "SKU", "商品名称", "大促", "渠道", "单位成本", "履约成本", "商家券", "平台补贴", "价保计提",
      "平台扣点率", "支付费率", "营销分摊率", "目标毛利率", "费率合计", "毛利底线裸价", "发布下限价格", "日常价", "历史最低价",
      "日常价上限系数", "历史价上限系数", "促销价格上限", "申请价", "申请价毛利额", "申请价毛利率", "下限与上限差",
      "规则冲突", "申请价上限核验", "申请价毛利核验"]
ws.cell(1, 1, f"{ENTITY} · 大促商品目标毛利底线测算").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bh))
for j, h in enumerate(bh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for r in ROWS:
    row = 4 + r["idx"]
    static_vals = [r["key"], r["sku"], r["name"], r["event"], r["channel"], r["cost"], r["fulfillment"], r["coupon"], r["subsidy"], r["pp_acc"],
                   r["platform"], r["payment"], r["marketing"], r["target"]]
    for j, v in enumerate(static_vals, 1):
        fmt = NUM2 if j in (6, 7, 8, 9, 10) else (PCT6 if j in (11, 12, 13, 14) else None)
        put(ws, row, j, v, fmt=fmt)
    vals = [
        (15, (f"=SUM(K{row}:M{row})", r["fee"]), PCT6),
        (16, (f"=ROUNDUP((F{row}+G{row}+H{row}+J{row}-I{row})/MAX(1-O{row}-N{row},0.01),2)", r["floor_raw"]), NUM2),
        (17, (f"=P{row}+'发布决策总览'!$B$11", r["floor"]), NUM2),
    ]
    for col, fv, fmt in vals: put(ws, row, col, fv, fmt=fmt)
    inputs2 = [(18, r["daily"], NUM2), (19, r["historical_low"], NUM2), (20, r["daily_cap"], INTG), (21, r["hist_cap"], INTG)]
    for col, v, fmt in inputs2: put(ws, row, col, v, fmt=fmt)
    more = [
        (22, (f"=ROUND(MIN(R{row}*T{row},S{row}*U{row}),2)", r["cap"]), NUM2),
    ]
    for col, fv, fmt in more: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 23, r["proposed"], fmt=NUM2)
    tail = [
        (24, (f"=ROUND(W{row}-H{row}+I{row}-J{row}-F{row}-G{row}-W{row}*O{row},2)", r["prop_margin_amt"]), NUM2),
        (25, (f"=X{row}/MAX(W{row},1)", r["prop_margin_rate"]), PCT6),
        (26, (f"=Q{row}-V{row}", r["floor_cap_gap"]), NUM2),
        (27, (f"=IF(Z{row}>0,\"冲突\",\"无冲突\")", "冲突" if r["conflict"] else "无冲突"), None),
        (28, (f"=IF(W{row}>V{row},\"超上限\",\"通过\")", "超上限" if r["proposed"] > r["cap"] else "通过"), None),
        (29, (f"=IF(Y{row}<N{row},\"低于底线\",\"通过\")", "低于底线" if r["prop_margin_rate"] < r["target"] else "通过"), None),
    ]
    for col, fv, fmt in tail: put(ws, row, col, fv, fmt=fmt)
autowidth(ws, [38, 16, 30, 12, 14, 12, 12, 10, 10, 10, 12, 12, 12, 12, 12, 14, 14, 12, 14, 14, 14, 14, 12, 14, 14, 14, 12, 14, 14])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 定价方案明细
ws = wb.create_sheet("定价方案明细")
dh = ["价格键", "SKU", "商品名称", "大促", "渠道", "申请价", "发布下限", "价格上限", "最终发布价", "修正类型",
      "单位毛利额", "单位毛利率", "目标毛利率", "毛利安全垫", "价保计提占比", "组内最低价", "组内最高价", "跨渠道价差率", "一致性结果",
      "发布决策", "计划备货件数", "发布覆盖件数", "预期GMV", "预期毛利额", "价保风险敞口", "价保计提", "回滚风险等级",
      "回滚目标价", "批次ID"]
ws.cell(1, 1, f"{ENTITY} · 大促促销定价方案与最终发布价").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dh))
for j, h in enumerate(dh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for r in ROWS:
    row = 4 + r["idx"]; gs = 4 + 3 * (r["idx"] // 3); ge = gs + 2
    for j, v in enumerate([r["key"], r["sku"], r["name"], r["event"], r["channel"]], 1): put(ws, row, j, v)
    vals = [
        (6, (f"='毛利底线测算'!W{row}", r["proposed"]), NUM2),
        (7, (f"='毛利底线测算'!Q{row}", r["floor"]), NUM2),
        (8, (f"='毛利底线测算'!V{row}", r["cap"]), NUM2),
        (9, (f"=IF(G{row}>H{row},H{row},MIN(MAX(F{row},G{row}),H{row}))", r["final"]), NUM2),
        (10, (f"=IF(I{row}=F{row},\"未修正\",IF(I{row}>F{row},\"上调修正\",\"下调修正\"))", r["adjustment"]), None),
        (11, (f"=ROUND(I{row}-'毛利底线测算'!H{row}+'毛利底线测算'!I{row}-'毛利底线测算'!J{row}-'毛利底线测算'!F{row}-'毛利底线测算'!G{row}-I{row}*'毛利底线测算'!O{row},2)", r["margin_amt"]), NUM2),
        (12, (f"=K{row}/MAX(I{row},1)", r["margin_rate"]), PCT6),
        (13, (f"='毛利底线测算'!N{row}", r["target"]), PCT6),
        (14, (f"=L{row}-M{row}", r["cushion"]), PCT6),
        (15, (f"='毛利底线测算'!J{row}/MAX(I{row},1)", r["pp_ratio"]), PCT6),
        (16, (f"=MIN(I{gs}:I{ge})", r["group_min"]), NUM2),
        (17, (f"=MAX(I{gs}:I{ge})", r["group_max"]), NUM2),
        (18, (f"=(Q{row}-P{row})/MAX(P{row},1)", r["consistency"]), PCT6),
        (19, (f"=IF(R{row}<='发布决策总览'!$B$5,\"通过\",\"不一致\")", r["consistency_result"]), None),
        (20, (f"=IF('毛利底线测算'!AA{row}=\"冲突\",\"暂缓发布\",IF(S{row}=\"不一致\",\"暂缓发布\",IF(L{row}<M{row},\"暂缓发布\",IF(J{row}=\"未修正\",\"直接发布\",\"修正发布\"))))", r["decision"]), None),
    ]
    for col, fv, fmt in vals: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 21, r["planned_units"], fmt=INT)
    tail = [
        (22, (f"=IF(T{row}=\"暂缓发布\",0,U{row})", r["release_units"]), INT),
        (23, (f"=ROUND(I{row}*V{row},2)", r["gmv"]), NUM2),
        (24, (f"=ROUND(K{row}*V{row},2)", r["margin_total"]), NUM2),
        (25, (f"=ROUND('毛利底线测算'!J{row}*V{row},2)", r["pp_exposure"]), NUM2),
        (26, (f"='毛利底线测算'!J{row}", r["pp_acc"]), NUM2),
        (27, (f"=IF(T{row}=\"暂缓发布\",\"不发布\",IF(OR(O{row}>'发布决策总览'!$B$6,N{row}<'发布决策总览'!$B$8,J{row}<>\"未修正\"),\"高\",IF(OR(O{row}>'发布决策总览'!$B$7,N{row}<'发布决策总览'!$B$9,R{row}>'发布决策总览'!$B$10),\"中\",\"低\")))", r["risk"]), None),
    ]
    for col, fv, fmt in tail: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 28, r["pre_price"], fmt=NUM2); put(ws, row, 29, r["batch_id"])
autowidth(ws, [38, 16, 30, 12, 14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14, 12, 12, 14, 12, 12, 14, 14, 14, 14, 14, 12, 12, 12, 14])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 价格规则核验
ws = wb.create_sheet("价格规则核验")
rh = ["价格键", "SKU", "大促", "渠道", "申请价", "价格上限", "申请价上限核验", "申请价毛利率", "目标毛利率", "申请价毛利核验",
      "发布下限", "下限上限差", "规则冲突", "最终发布价", "最终毛利率", "最终毛利核验", "最终上限核验", "跨渠道价差率", "一致性结果",
      "价保计提占比", "价保核验", "综合规则结论", "发布决策", "核验处置建议"]
ws.cell(1, 1, f"{ENTITY} · 平台价格规则与价保核验").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rh))
for j, h in enumerate(rh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for r in ROWS:
    row = 4 + r["idx"]
    pp_verdict = "通过" if r["pp_ratio"] <= PP_WATCH else ("关注" if r["pp_ratio"] <= PP_HIGH else "高风险")
    final_margin_verdict = "通过" if r["margin_rate"] >= r["target"] else "未通过"
    final_cap_verdict = "通过" if r["final"] <= r["cap"] else "未通过"
    comprehensive = "未通过" if (r["conflict"] or final_margin_verdict == "未通过" or final_cap_verdict == "未通过" or r["consistency_result"] == "不一致") else "通过"
    if r["conflict"]:
        advice = "发布下限高于促销上限，退回定价经理重新测算"
    elif r["consistency_result"] == "不一致":
        advice = "三渠道价差超过3%，统一重报后再进入批次"
    elif r["proposed"] > r["cap"] and r["decision"] == "修正发布":
        advice = "申请价超上限，按促销价格上限修正后发布"
    elif r["prop_margin_rate"] < r["target"] and r["decision"] == "修正发布":
        advice = "申请价低于毛利底线，上调至发布下限后发布"
    elif r["decision"] == "暂缓发布":
        advice = "核验未通过，暂缓发布并保留证据"
    else:
        advice = "核验通过，按批次计划发布"
    for j, v in enumerate([r["key"], r["sku"], r["event"], r["channel"]], 1): put(ws, row, j, v)
    vals = [
        (5, (f"='毛利底线测算'!W{row}", r["proposed"]), NUM2),
        (6, (f"='毛利底线测算'!V{row}", r["cap"]), NUM2),
        (7, (f"='毛利底线测算'!AB{row}", "超上限" if r["proposed"] > r["cap"] else "通过"), None),
        (8, (f"='毛利底线测算'!Y{row}", r["prop_margin_rate"]), PCT6),
        (9, (f"='毛利底线测算'!N{row}", r["target"]), PCT6),
        (10, (f"='毛利底线测算'!AC{row}", "低于底线" if r["prop_margin_rate"] < r["target"] else "通过"), None),
        (11, (f"='毛利底线测算'!Q{row}", r["floor"]), NUM2),
        (12, (f"='毛利底线测算'!Z{row}", r["floor_cap_gap"]), NUM2),
        (13, (f"='毛利底线测算'!AA{row}", "冲突" if r["conflict"] else "无冲突"), None),
        (14, (f"='定价方案明细'!I{row}", r["final"]), NUM2),
        (15, (f"='定价方案明细'!L{row}", r["margin_rate"]), PCT6),
        (16, (f"=IF(O{row}>=I{row},\"通过\",\"未通过\")", final_margin_verdict), None),
        (17, (f"=IF(N{row}<=F{row},\"通过\",\"未通过\")", final_cap_verdict), None),
        (18, (f"='定价方案明细'!R{row}", r["consistency"]), PCT6),
        (19, (f"='定价方案明细'!S{row}", r["consistency_result"]), None),
        (20, (f"='定价方案明细'!O{row}", r["pp_ratio"]), PCT6),
        (21, (f"=IF(T{row}<='发布决策总览'!$B$7,\"通过\",IF(T{row}<='发布决策总览'!$B$6,\"关注\",\"高风险\"))", pp_verdict), None),
        (22, (f"=IF(OR(M{row}=\"冲突\",P{row}=\"未通过\",Q{row}=\"未通过\",S{row}=\"不一致\"),\"未通过\",\"通过\")", comprehensive), None),
        (23, (f"='定价方案明细'!T{row}", r["decision"]), None),
    ]
    for col, fv, fmt in vals: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 24, advice)
autowidth(ws, [38, 16, 12, 14, 12, 12, 14, 14, 12, 14, 12, 12, 12, 12, 12, 14, 14, 14, 12, 14, 12, 14, 12, 56])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 批量发布计划
ws = wb.create_sheet("批量发布计划")
ph = ["批次ID", "大促", "渠道", "发布时点", "发布负责人", "明细行数", "直接发布", "修正发布", "暂缓发布", "发布行数",
      "发布覆盖率", "计划件数", "发布件数", "预期GMV", "预期毛利额", "价保敞口", "高风险条数", "中风险条数", "低风险条数",
      "批次动作", "回滚预案等级", "回滚触发器", "回滚责任人", "回滚时限"]
ws.cell(1, 1, f"{ENTITY} · 大促销售价格批量发布计划").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for bi, b in enumerate(BATCHES):
    row = 4 + bi; bid = b["batch_id"]
    for j, v in enumerate([bid, b["event"], b["channel"], b["release_time"], b["owner"]], 1): put(ws, row, j, v)
    vals = [
        (6, (f"=COUNTIF('定价方案明细'!$AC$4:$AC$51,\"{bid}\")", b["count"]), INT),
        (7, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$T$4:$T$51,\"直接发布\")", b["direct"]), INT),
        (8, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$T$4:$T$51,\"修正发布\")", b["corrected"]), INT),
        (9, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$T$4:$T$51,\"暂缓发布\")", b["hold"]), INT),
        (10, (f"=G{row}+H{row}", b["publish_rows"]), INT),
        (11, (f"=J{row}/MAX(F{row},1)", b["coverage"]), PCT6),
        (12, (f"=SUMIFS('定价方案明细'!$U$4:$U$51,'定价方案明细'!$AC$4:$AC$51,\"{bid}\")", b["planned"]), INT),
        (13, (f"=SUMIFS('定价方案明细'!$V$4:$V$51,'定价方案明细'!$AC$4:$AC$51,\"{bid}\")", b["released"]), INT),
        (14, (f"=SUMIFS('定价方案明细'!$W$4:$W$51,'定价方案明细'!$AC$4:$AC$51,\"{bid}\")", bxsum(bid, "gmv")), NUM2),
        (15, (f"=SUMIFS('定价方案明细'!$X$4:$X$51,'定价方案明细'!$AC$4:$AC$51,\"{bid}\")", bxsum(bid, "margin_total")), NUM2),
        (16, (f"=SUMIFS('定价方案明细'!$Y$4:$Y$51,'定价方案明细'!$AC$4:$AC$51,\"{bid}\")", bxsum(bid, "pp_exposure")), NUM2),
        (17, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$AA$4:$AA$51,\"高\")", b["high"]), INT),
        (18, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$AA$4:$AA$51,\"中\")", b["medium"]), INT),
        (19, (f"=COUNTIFS('定价方案明细'!$AC$4:$AC$51,\"{bid}\",'定价方案明细'!$AA$4:$AA$51,\"低\")", b["low"]), INT),
        (20, (f"=IF(I{row}=0,\"全量发布\",IF(J{row}>='发布决策总览'!$B$12,\"部分发布\",\"暂停批次\"))", b["action"]), None),
        (21, (f"=IF(Q{row}>0,\"一级盯防\",IF(R{row}>0,\"二级盯防\",\"常规监控\"))", b["rollback_level"]), None),
    ]
    for col, fv, fmt in vals: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 22, "毛利率破底线、价保赔付超阈、跨渠道价差扩大或平台价异常")
    put(ws, row, 23, f'{b["owner"]}+定价经理'); put(ws, row, 24, "高风险30分钟/中风险2小时/低风险4小时")
autowidth(ws, [14, 12, 14, 20, 16, 10, 10, 10, 10, 10, 12, 12, 12, 14, 14, 14, 12, 12, 12, 12, 14, 58, 24, 34])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 回滚预案清单
ws = wb.create_sheet("回滚预案清单")
rbh = ["价格键", "批次ID", "大促", "渠道", "最终发布价", "回滚目标价", "发布决策", "风险等级", "毛利安全垫", "价保计提占比",
       "回滚触发条件", "回滚动作", "责任岗位", "处置时限", "复核要求"]
ws.cell(1, 1, f"{ENTITY} · 大促价格回滚预案清单").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rbh))
for j, h in enumerate(rbh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for r in ROWS:
    row = 4 + r["idx"]
    for j, v in enumerate([r["key"], r["batch_id"], r["event"], r["channel"]], 1): put(ws, row, j, v)
    vals = [
        (5, (f"='定价方案明细'!I{row}", r["final"]), NUM2),
        (6, r["pre_price"], NUM2),
        (7, (f"='定价方案明细'!T{row}", r["decision"]), None),
        (8, (f"='定价方案明细'!AA{row}", r["risk"]), None),
        (9, (f"='定价方案明细'!N{row}", r["cushion"]), PCT6),
        (10, (f"='定价方案明细'!O{row}", r["pp_ratio"]), PCT6),
    ]
    for col, fv, fmt in vals:
        if isinstance(fv, tuple): put(ws, row, col, fv, fmt=fmt)
        else: put(ws, row, col, fv, fmt=fmt)
    put(ws, row, 11, r["rollback_trigger"]); put(ws, row, 12, r["rollback_action"])
    put(ws, row, 13, f'{r["owner"]}+定价经理'); put(ws, row, 14, r["rollback_deadline"])
    put(ws, row, 15, "回滚后24小时内复核价保赔付、毛利与渠道价差")
autowidth(ws, [38, 14, 12, 14, 12, 12, 12, 10, 12, 14, 58, 48, 24, 18, 48])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与金额勾稽").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
BATCH_GMV_X = sum((bxsum(b["batch_id"], "gmv") for b in BATCHES), 0.0)
BATCH_MARGIN_X = sum((bxsum(b["batch_id"], "margin_total") for b in BATCHES), 0.0)
BATCH_PP_X = sum((bxsum(b["batch_id"], "pp_exposure") for b in BATCHES), 0.0)
checks = [
    ("价格方案行数", f"=COUNTA({DTL}!$A$4:$A$51)", 48, f"=COUNTA({SNAP}!$A$30:$A$77)", 48, INT, "8SKU×2大促×3渠道"),
    ("发布批次数", f"=COUNTA({BAT}!$A$4:$A$9)", 6, f"=COUNTA({SNAP}!$A$82:$A$87)", 6, INT, "2大促×3渠道"),
    ("发布决策合计", f"=COUNTIF({DTL}!$T$4:$T$51,\"直接发布\")+COUNTIF({DTL}!$T$4:$T$51,\"修正发布\")+COUNTIF({DTL}!$T$4:$T$51,\"暂缓发布\")", 48,
     f"=COUNTA({DTL}!$A$4:$A$51)", 48, INT, "直接+修正+暂缓"),
    ("修正类型合计", f"=COUNTIF({DTL}!$J$4:$J$51,\"未修正\")+COUNTIF({DTL}!$J$4:$J$51,\"上调修正\")+COUNTIF({DTL}!$J$4:$J$51,\"下调修正\")", 48,
     f"=COUNTA({DTL}!$A$4:$A$51)", 48, INT, "三类修正互斥"),
    ("回滚风险合计", f"=COUNTIF({DTL}!$AA$4:$AA$51,\"高\")+COUNTIF({DTL}!$AA$4:$AA$51,\"中\")+COUNTIF({DTL}!$AA$4:$AA$51,\"低\")+COUNTIF({DTL}!$AA$4:$AA$51,\"不发布\")", 48,
     f"=COUNTA({DTL}!$A$4:$A$51)", 48, INT, "高/中/低/不发布"),
    ("申请价超上限行数", f"=COUNTIF({BOT}!$AB$4:$AB$51,\"超上限\")", PROPOSAL_CAP_VIOL,
     f"=COUNTIF('价格规则核验'!$G$4:$G$51,\"超上限\")", PROPOSAL_CAP_VIOL, INT, "毛利测算表=规则核验表"),
    ("申请价低于底线行数", f"=COUNTIF({BOT}!$AC$4:$AC$51,\"低于底线\")", PROPOSAL_MARGIN_VIOL,
     f"=COUNTIF('价格规则核验'!$J$4:$J$51,\"低于底线\")", PROPOSAL_MARGIN_VIOL, INT, "毛利测算表=规则核验表"),
    ("规则冲突行数", f"=COUNTIF({BOT}!$AA$4:$AA$51,\"冲突\")", CONFLICT_COUNT,
     f"=COUNTIF('价格规则核验'!$M$4:$M$51,\"冲突\")", CONFLICT_COUNT, INT, "发布下限高于促销上限"),
    ("跨渠道不一致行数", f"=COUNTIF({DTL}!$S$4:$S$51,\"不一致\")", CONSISTENCY_FAIL_ROWS,
     f"=COUNTIF('价格规则核验'!$S$4:$S$51,\"不一致\")", CONSISTENCY_FAIL_ROWS, INT, "定价明细=规则核验"),
    ("跨渠道不一致组数", f"=COUNTIF({DTL}!$S$4:$S$51,\"不一致\")/3", CONSISTENCY_FAIL_GROUPS,
     f"=COUNTIF('价格规则核验'!$S$4:$S$51,\"不一致\")/3", CONSISTENCY_FAIL_GROUPS, INTG, "不一致行数/每组3渠道"),
    ("计划件数勾稽", f"=SUM({DTL}!$U$4:$U$51)", PLANNED_UNITS, f"=SUM({BAT}!$L$4:$L$9)", PLANNED_UNITS, INT, "明细=批次"),
    ("发布件数勾稽", f"=SUM({DTL}!$V$4:$V$51)", RELEASED_UNITS, f"=SUM({BAT}!$M$4:$M$9)", RELEASED_UNITS, INT, "明细=批次"),
    ("预期GMV勾稽", f"=SUM({DTL}!$W$4:$W$51)", TOTAL_GMV_X, f"=SUM({BAT}!$N$4:$N$9)", BATCH_GMV_X, NUM2, "金额勾稽差必须为0"),
    ("预期毛利额勾稽", f"=SUM({DTL}!$X$4:$X$51)", TOTAL_MARGIN_X, f"=SUM({BAT}!$O$4:$O$9)", BATCH_MARGIN_X, NUM2, "金额勾稽差必须为0"),
    ("价保敞口勾稽", f"=SUM({DTL}!$Y$4:$Y$51)", TOTAL_PP_X, f"=SUM({BAT}!$P$4:$P$9)", BATCH_PP_X, NUM2, "金额勾稽差必须为0"),
]
for i, (name, lf, lv, rf, rv, fmt, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, (lf, lv), fmt=fmt); put(ws, i, 3, (rf, rv), fmt=fmt)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0.0), fmt=NUM2)
    put(ws, i, 5, (f"=IF(ABS(D{i})<0.005,\"通过\",\"失败\")", "通过")); put(ws, i, 6, note)
notes = [
    "计数闭合：48价格行=8SKU×2大促×3渠道；6批次=2大促×3渠道；决策、修正、风险分类合计均为48。",
    "金额勾稽：预期GMV、预期毛利额、价保风险敞口均要求明细汇总=批次汇总，ROUND后差异为0.00元。",
    "暂缓发布行不计入发布覆盖件数、GMV、毛利额和价保敞口；其发布前价格快照保留用于重定价。",
    "跨渠道一致性按同SKU同大促三渠道为一组，任一组不一致则三渠道均暂缓发布。",
]
for k, n in enumerate(notes, 22):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 18, 18, 12, 10, 58]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 底稿快照（附件输入的交付物内唯一快照；行位固定）
ws = wb.create_sheet("底稿快照")
ws.cell(1, 1, f"{ENTITY} · 大促调价发布计算底稿快照").font = TF; ws.merge_cells("A1:Z1")
ws.cell(3, 1, "本表固化附件02-05输入：SKU快照行7-14、渠道参数行18-20、大促规则行24-25、价格申请行30-77、发布批次行82-87。分析表按行序引用。").font = NF
ws.merge_cells("A3:Z3"); ws.row_dimensions[3].height = 30
ws.cell(5, 1, "SKU主数据快照").font = HF
sku_headers = ["SKU", "商品名称", "类目", "单位成本", "履约成本", "日常价", "可售库存", "618目标毛利率", "双11目标毛利率", "历史低价系数", "备货基数"]
for j, h in enumerate(sku_headers, 1): put(ws, 6, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKU_ROWS, 7):
    vals = [s[0], s[1], s[2], f2(s[3]), f2(s[4]), f2(s[5]), int(s[6]), s[7], s[8], s[9], int(s[10])]
    fmts = {4: NUM2, 5: NUM2, 6: NUM2, 7: INT, 8: PCT6, 9: PCT6, 10: INTG, 11: INT}
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=fmts.get(j))
ws.cell(16, 1, "渠道参数快照").font = HF
ch_headers = ["渠道", "平台扣点率", "支付费率", "营销分摊率", "价保天数", "历史低价偏移", "平台补贴调整", "价保计提调整", "渠道负责人"]
for j, h in enumerate(ch_headers, 1): put(ws, 17, j, h, bold=True, fill=HDR)
for i, c in enumerate(CHANNELS, 18):
    vals = [c["name"], c["platform"], c["payment"], c["marketing"], c["pp_days"], c["hist_offset"], c["subsidy_adj"], c["pp_add"], c["owner"]]
    fmts = {2: PCT6, 3: PCT6, 4: PCT6, 5: INT, 6: INTG, 7: NUM2, 8: NUM2}
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=fmts.get(j))
ws.cell(22, 1, "大促规则快照").font = HF
ev_headers = ["大促", "开始日", "结束日", "日常价上限系数", "历史价上限系数", "批次发布日期"]
for j, h in enumerate(ev_headers, 1): put(ws, 23, j, h, bold=True, fill=HDR)
for i, e in enumerate(EVENTS, 24):
    vals = [e["name"], e["start"], e["end"], e["daily_cap"], e["hist_cap"], e["release_date"]]
    fmts = {2: "yyyy-mm-dd", 3: "yyyy-mm-dd", 4: INTG, 5: INTG}
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=fmts.get(j))
ws.cell(28, 1, "价格申请快照（48行）").font = HF
price_headers = ["价格键", "SKU", "商品名称", "类目", "大促", "渠道", "单位成本", "履约成本", "日常价", "可售库存", "历史最低价", "发布前价格", "申请价",
                 "商家券", "平台补贴", "价保计提", "计划备货件数", "目标毛利率", "平台扣点率", "支付费率", "营销分摊率", "日常价上限系数", "历史价上限系数", "批次ID", "发布时点", "价保天数"]
for j, h in enumerate(price_headers, 1): put(ws, 29, j, h, bold=True, fill=HDR)
ws.row_dimensions[29].height = 40
for i, r in enumerate(ROWS, 30):
    vals = [r["key"], r["sku"], r["name"], r["category"], r["event"], r["channel"], r["cost"], r["fulfillment"], r["daily"], r["inventory"],
            r["historical_low"], r["pre_price"], r["proposed"], r["coupon"], r["subsidy"], r["pp_acc"], r["planned_units"], r["target"],
            r["platform"], r["payment"], r["marketing"], r["daily_cap"], r["hist_cap"], r["batch_id"], r["release_time"], r["pp_days"]]
    fmts = {7: NUM2, 8: NUM2, 9: NUM2, 10: INT, 11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2, 15: NUM2, 16: NUM2,
            17: INT, 18: PCT6, 19: PCT6, 20: PCT6, 21: PCT6, 22: INTG, 23: INTG, 26: INT}
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=fmts.get(j))
ws.cell(80, 1, "发布批次快照（6行）").font = HF
batch_headers = ["批次ID", "大促", "渠道", "计划发布时点", "渠道负责人", "定价复核人", "发布操作人"]
for j, h in enumerate(batch_headers, 1): put(ws, 81, j, h, bold=True, fill=HDR)
for i, b in enumerate(BATCHES, 82):
    vals = [b["batch_id"], b["event"], b["channel"], b["release_time"], b["owner"], "定价经理", "价格管理员"]
    for j, v in enumerate(vals, 1): put(ws, i, j, v)
autowidth(ws, [38, 16, 30, 10, 12, 14, 12, 12, 12, 12, 14, 12, 12, 10, 10, 10, 14, 12, 12, 12, 12, 14, 14, 14, 20, 10])
wrap_all(ws, 1); ws.freeze_panes = "A6"

sem_err, formula_count = validate_formula_semantics(wb)
out = os.path.join(DEL, DELIVERABLE_FILE)
save_cached(wb, out)
cache_err, cached_count = validate_cached_file(out)
assert formula_count == cached_count
print("formula_semantics_max_error=", sem_err, "cached_readback_max_error=", cache_err, "formulas=", formula_count)
print("saved", out)

# ---------- stats/spec/TASK/docs ----------
def fmt_money(x): return f"{float(x):,.2f}"
def fmt_int(x): return f"{int(x):,}"
def pct6f(x): return f"{float(x)*100:.6f}%"
FAIL_GROUP_LABELS = []
for gi in range(0, len(ROWS), 3):
    if ROWS[gi]["consistency_result"] == "不一致":
        FAIL_GROUP_LABELS.append(f'{ROWS[gi]["sku"]}（{ROWS[gi]["event"]}，价差率{pct6f(ROWS[gi]["consistency"])}）')
CONFLICT_KEYS = [r["key"] for r in ROWS if r["conflict"]]
CAP_VIOL_KEYS = [r["key"] for r in ROWS if r["proposed"] > r["cap"]]
CAP_CORRECT_PUBLISH = sum(1 for r in ROWS if r["proposed"] > r["cap"] and r["decision"] == "修正发布")
MARGIN_VIOL_KEYS = [r["key"] for r in ROWS if r["prop_margin_rate"] < r["target"]]
BATCH_SUMMARY = "；".join(f'{b["batch_id"]} {b["direct"]}/{b["corrected"]}/{b["hold"]}' for b in BATCHES)
BATCH_UNIT_SUMMARY = "；".join(f'{b["batch_id"]}发布{b["released"]}件/计划{b["planned"]}件' for b in BATCHES)
HIGH_RISK_ROWS = sum(1 for r in ROWS if r["risk"] == "高")
PUBLISH_ROWS = DECISION_CNT["直接发布"] + DECISION_CNT["修正发布"]
HOLD_RATE = DECISION_CNT["暂缓发布"] / len(ROWS)
RELEASE_COVERAGE = RELEASED_UNITS / PLANNED_UNITS

S2 = "零售定价管理工作流"
S3 = "发布商品销售价格"
SKILL_DESC = "零售定价管理工作流是“商品与品类经营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“成本、竞争或需求发生变化”启动，编排原子Skill并交付“形成并执行合规价格方案”。"
ROLES = "首席商品官、商品总监、品类经理、类目运营经理、品牌商品经理、买手、选品经理、商品企划经理、商品计划师、定价总监、定价经理、促销规划经理"
ABILITY_OPTIONS = "测算商品目标毛利 ||| 制定商品定价方案 ||| 核验商品价格规则 ||| 发布商品销售价格"
ABILITY_PICK = [0, 1, 2, 3]

prompt = f"""你是{ENTITY}定价经理。{COMPANY}正在统一执行2026年618大促与双11大促的在售商品调价发布，范围为8个核心SKU×2场大促×3个线上渠道（天猫旗舰店、京东自营店、抖音商城），共48个价格方案行。本题是大促调价发布，不是新品上市定价发布；不得按新品建档、首发价审批或新品毛利假设处理。

现提供：附件01大促调价任务书与口径规则（目标毛利底线、促销价格上限、发布决策、批次与回滚口径）；附件02商品成本与库存台账（8个SKU成本、履约成本、日常价、库存、目标毛利率与备货基数）；附件03大促促销定价申请单（48行申请价、商家券、平台补贴、价保计提、计划备货件数与发布前价格）；附件04平台价格规则与价保台账（渠道费率、价保天数、大促价格上限系数、历史最低价）；附件05发布批次与回滚规则矩阵（6个发布批次、触发矩阵、核验矩阵）。

请完成：①测算每个价格行的大促目标毛利底线，单位毛利额=发布价-商家券+平台补贴-价保计提-单位成本-履约成本-发布价×费率合计，单位毛利率=单位毛利额/发布价，发布下限=毛利底线裸价+0.50元安全垫；②制定促销定价方案，申请价低于发布下限则上调、高于促销价格上限则下调，输出最终发布价与修正类型；③核验平台价格规则与价保，促销价格上限=min(日常价×大促日常价上限系数,历史最低价×大促历史价上限系数)，识别规则冲突、申请价超上限、申请价低于底线与价保风险；④核验同SKU同大促三渠道价差率，跨渠道价差率>3.000000%的组三渠道均暂缓发布；⑤按6个大促×渠道批次输出批量发布计划，统计直接发布、修正发布、暂缓发布、发布件数、GMV、毛利额与价保敞口；⑥输出逐行回滚预案，明确触发条件、回滚目标价、责任岗位和处置时限，并复核48行计数闭合及金额勾稽差为0。

交付《{DELIVERABLE_FILE}》。所有关键计算必须保留真实Excel公式，数字可由附件独立复算，金额保留2位、比率保留6位。"""

steps = [
    "锁定大促调价口径：读取附件01/02，确认范围为8个在售SKU×618/双11×3渠道共48行；区分大促调价与新品上市定价，单位成本、履约成本、目标毛利率、日常价与库存逐项落位。",
    "测算目标毛利底线：按渠道费率合计、商家券、平台补贴、价保计提、单位成本与履约成本计算毛利底线裸价，叠加0.50元安全垫形成发布下限，并同步计算申请价毛利率。",
    "制定促销定价方案：按min/max逻辑修正申请价，低于发布下限上调、高于促销价格上限下调，输出最终发布价、修正类型、单位毛利额、单位毛利率与毛利安全垫。",
    "核验价格规则与价保：用日常价上限系数和历史价上限系数计算促销价格上限，识别申请价超上限、低于底线、发布下限与上限冲突；按价保计提占比2.5%高险线、1.5%关注线分级。",
    "判定发布与批次计划：按同SKU同大促三渠道最高/最低发布价计算价差率，>3%整组暂缓；汇总6个批次的直接/修正/暂缓行数、发布件数、GMV、毛利额、价保敞口与批次动作。",
    "输出回滚预案并闭合：逐行给出回滚目标价、触发条件、动作、责任岗位与时限；复核48行、16个跨渠道组、6批次、决策/修正/风险分类合计及GMV/毛利/价保三项金额勾稽差均为0。",
]

golden = f"""《大促销售价格批量发布报告》目标结论
（{ENTITY} · 618/双11大促调价发布 · 报告基准日2026-11-20）

一、总体结论
本次覆盖8个在售SKU×2场大促×3个渠道，共48个价格方案行、16个跨渠道一致性组、6个发布批次。发布决策：直接发布{DECISION_CNT['直接发布']}行、修正发布{DECISION_CNT['修正发布']}行、暂缓发布{DECISION_CNT['暂缓发布']}行，合计48行。修正类型：未修正{ADJ_CNT['未修正']}行、上调修正{ADJ_CNT['上调修正']}行、下调修正{ADJ_CNT['下调修正']}行。计划备货{fmt_int(PLANNED_UNITS)}件，发布覆盖{fmt_int(RELEASED_UNITS)}件，覆盖率{pct6f(RELEASE_COVERAGE)}；预期GMV {fmt_money(GMV_TOTAL)}元，预期毛利额{fmt_money(MARGIN_TOTAL)}元，加权毛利率{pct6f(WEIGHTED_MARGIN)}，价保风险敞口{fmt_money(PP_TOTAL)}元。

二、目标毛利底线测算
48行均按“发布价-商家券+平台补贴-价保计提-单位成本-履约成本-发布价×费率合计”测算单位毛利额，并以发布价为分母计算毛利率。发布下限=毛利底线裸价+0.50元安全垫。申请价低于目标毛利底线{PROPOSAL_MARGIN_VIOL}行：{'; '.join(MARGIN_VIOL_KEYS)}。其中BB-MILK-02双11京东申请价毛利率17.680157%低于19.000000%底线，系统上调至197.83元后毛利率19.183137%，可修正发布。

三、平台价格规则与价保核验
申请价超促销价格上限{PROPOSAL_CAP_VIOL}行，全部集中在BB-MILK-01两场大促三渠道：申请价均高于按日常价/历史最低价系数计算的上限，系统均执行下调修正，其中{CAP_CORRECT_PUBLISH}行可修正发布、1行因规则冲突暂缓。规则冲突{CONFLICT_COUNT}行：BB-MILK-01双11大促京东自营店发布下限209.23元高于促销上限206.87元，差2.36元，最终毛利率19.374486%低于20.000000%目标，暂缓发布。价保核验按计提占比分级：>2.500000%为高风险、>1.500000%为关注；价保高风险{sum(1 for r in ROWS if r['pp_ratio'] > PP_HIGH)}行，京东30天价保渠道是主要暴露来源。

四、跨渠道一致性与暂缓发布
同SKU同大促三渠道价差率上限为3.000000%。不一致{CONSISTENCY_FAIL_GROUPS}组、{CONSISTENCY_FAIL_ROWS}行：{'；'.join(FAIL_GROUP_LABELS)}。这些组三渠道均暂缓发布，不进入对应批次。暂缓发布合计{DECISION_CNT['暂缓发布']}行，其中9行来自跨渠道不一致、1行来自发布下限与促销上限冲突。

五、批量发布计划
6个批次均为部分发布，行数分布（直接/修正/暂缓）为：{BATCH_SUMMARY}。发布件数闭合为：{BATCH_UNIT_SUMMARY}。618三个渠道均为7/8行可发布，覆盖率87.500000%；双11天猫与抖音为6/8行可发布，覆盖率75.000000%；双11京东为5/8行可发布，覆盖率62.500000%，是受规则冲突和一致性暂缓影响最大的批次。

六、回滚预案
回滚风险等级：高{RISK_CNT['高']}行、中{RISK_CNT['中']}行、低{RISK_CNT['低']}行、不发布{RISK_CNT['不发布']}行。高风险行30分钟内恢复发布前价格并冻结批次追加；中风险行2小时内评估价差与赔付；低风险行4小时内常规处置；暂缓行保留发布前价格快照并退回重新测算。所有48行均有发布前价格快照、责任岗位和处置时限。

七、闭合与可追溯
计数闭合：48价格行=8SKU×2大促×3渠道，16组=48/3，6批次=2×3；决策、修正、风险分类合计均为48。金额勾稽：明细汇总的预期GMV、预期毛利额、价保敞口分别等于批次汇总，三项勾稽差均为0.00元。交付物含{formula_count}个真实Excel公式与{cached_count}个OOXML缓存，公式语义复算最大误差{sem_err}，缓存回读最大误差{cache_err}。"""

rubrics = [
    ["目标毛利底线测算完整且正确", f"48行均须按统一公式计算费率合计、毛利底线裸价、发布下限和申请价毛利率；发布下限=毛利底线裸价+0.50元；申请价低于底线{PROPOSAL_MARGIN_VIOL}行且位置正确", "大促调价的首要约束是目标毛利底线，成本、履约、券、补贴、价保计提和渠道费率缺一即失真", "附件01毛利核算口径、附件02成本台账、附件03申请单、交付物毛利底线测算", "48行容差±0；金额±0.01元；费率/毛利率±0.000001", "允许列顺序调整，但分子分母、0.50元安全垫和ROUNDUP口径不得改变", "只比较申请价与成本、不计算费率合计或漏掉价保计提——目标毛利底线测算失败"],
    ["促销定价方案制定与修正逻辑正确", f"最终发布价按低于下限上调、高于上限下调生成；修正类型闭合：未修正{ADJ_CNT['未修正']}、上调{ADJ_CNT['上调修正']}、下调{ADJ_CNT['下调修正']}；BB-MILK-01六行下调、BB-MILK-02双11京东上调至197.83元", "促销定价方案必须同时满足毛利底线和平台价格上限，修正方向是发布决策的直接依据", "附件01发布决策口径、附件03申请单、交付物定价方案明细", "48行最终价±0.01元；三类修正合计48；单格修正方向不得错误", "允许安全垫参数单元格引用形式不同，但发布价必须可由申请价、下限和上限复算", "直接照抄申请价、不区分上调/下调、或修正后仍越界——定价方案制定失败"],
    ["平台价格规则核验正确", f"促销价格上限=min(日常价×大促系数,历史最低价×历史系数)；申请价超上限{PROPOSAL_CAP_VIOL}行且全部为BB-MILK-01；规则冲突{CONFLICT_COUNT}行为BB-MILK-01双11京东，发布下限209.23元高于上限206.87元", "平台规则核验决定能否发布，历史最低价和大促系数不能用日常价简单替代", "附件04大促价格规则/历史价格台账、交付物价格规则核验", "超上限计数±0；冲突计数±0；关键价差2.36元±0.01元", "允许增加平台规则说明列，但上限公式与冲突判定必须一致", "只看日常价不看历史最低价，或漏判发布下限高于上限——价格规则核验失败"],
    ["价保核验与风险敞口正确", f"价保计提纳入单位毛利；价保占比>2.5%高风险、>1.5%关注；价保风险敞口合计{fmt_money(PP_TOTAL)}元，京东30天价保暴露被单独识别", "大促价保赔付会直接侵蚀毛利，尤其在长价保周期渠道，必须进入定价和回滚预案", "附件03价保计提、附件04价保口径、交付物价格规则核验/批量发布计划", "价保占比±0.000001；敞口金额±0.01元；高/关注阈值不得混淆", "允许按渠道补充说明，但价保计提必须同时影响毛利与风险分级", "把价保当天后售后问题而不进毛利模型，或只给总计不识别渠道暴露——价保核验失败"],
    ["跨渠道一致性核验正确", f"同SKU同大促三渠道价差率=(最高发布价-最低发布价)/最低发布价；>3%整组暂缓；不一致{CONSISTENCY_FAIL_GROUPS}组{CONSISTENCY_FAIL_ROWS}行：{'；'.join(FAIL_GROUP_LABELS)}", "大促期间跨渠道价差会引发平台比价、价保与渠道秩序风险，整组联动是本题关键判定", "附件01发布决策口径、附件05发布核验矩阵、交付物定价方案明细/价格规则核验", "价差率±0.000001；不一致组数/行数±0；每组必须3行联动", "允许用条件格式突出不一致，但公式口径和整组暂缓逻辑不得变化", "只逐渠道单独判定、不计算三渠道极差，或不一致组仍发布——一致性核验失败"],
    ["批量发布决策与批次计划正确", f"发布决策闭合：直接{DECISION_CNT['直接发布']}、修正{DECISION_CNT['修正发布']}、暂缓{DECISION_CNT['暂缓发布']}；6个批次均部分发布，行数分布为{BATCH_SUMMARY}；发布覆盖{fmt_int(RELEASED_UNITS)}/{fmt_int(PLANNED_UNITS)}件", "批量发布必须把行级核验转化为批次执行计划，暂缓行不得计入发布件数与GMV", "附件05发布批次日历、交付物批量发布计划/发布决策总览", "决策计数±0；批次计数±0；覆盖率±0.000001；发布件数±0", "允许批次表增加操作列，但直接/修正/暂缓优先级和批次聚合必须一致", "把暂缓行计入发布、批次合计不等于48或只看单场大促——批量发布失败"],
    ["回滚预案输出完整合理", f"48行均有回滚目标价、触发条件、动作、责任岗位和时限；风险分布高{RISK_CNT['高']}/中{RISK_CNT['中']}/低{RISK_CNT['低']}/不发布{RISK_CNT['不发布']}；高风险30分钟、中风险2小时、低风险4小时", "大促价格发布后必须可逆，回滚预案要绑定发布前价格快照和量化触发条件", "附件05回滚触发矩阵、交付物回滚预案清单", "48行预案数±0；四类风险合计48；时限与等级匹配", "允许措辞差异，但触发条件必须与毛利、价保、价差或平台异常关联", "只写原则不给逐行预案，或暂缓行无重定价路径——回滚预案失败"],
    ["数据勾稽与计数闭合正确", f"48价格行=8SKU×2大促×3渠道；16组=48/3；6批次=2×3；决策/修正/风险分类合计均为48；计划件数{fmt_int(PLANNED_UNITS)}、发布件数{fmt_int(RELEASED_UNITS)}、GMV {fmt_money(GMV_TOTAL)}元、毛利额{fmt_money(MARGIN_TOTAL)}元、价保敞口{fmt_money(PP_TOTAL)}元的明细与批次勾稽差均为0", "勾稽闭合是批量发布可信性的底线，任一明细与批次不一致都不能执行", "附件01统计口径、交付物统计与核验/各表校验区", "全部计数±0；金额勾稽差=0.00元", "允许校验区位置不同，但每项闭合关系必须有公式或可复算路径", "计数不闭合、暂缓行混入金额、明细合计与批次合计不一致——勾稽失败"],
    ["金额精度、公式真实性与可追溯正确", f"金额Decimal/ROUND_HALF_UP保留2位，比率保留6位；交付物含{formula_count}个真实公式和{cached_count}个OOXML缓存，语义复算误差{sem_err}、缓存回读误差{cache_err}", "批量价格发布是执行型交付，硬编码结果无法审计，公式与缓存必须同时可靠", "附件01金额精度口径、deliverables工作簿全部公式与底稿快照", "金额±0.01元；比率±0.000001；缓存回读误差必须为0", "允许工作表命名微调，但关键计算链路必须保留公式且可追溯到底稿快照", "全为静态值、公式无缓存、附件直接泄漏结果数字或快照缺失——交付物可追溯失败"],
    ["大促价格治理洞察与执行建议（加分项）", "提出至少1条基于实算结果的治理洞察，例如：BB-MILK-01在双11京东出现发布下限高于促销上限，说明奶粉类目历史低价约束与高目标毛利不可兼得，应提前在历史低价形成期预留价盘空间；或BB-FEED-01两场大促三渠道价差过大，说明辅食引流价缺少跨渠道协同，应建立统一最低价 corridor", "治理洞察把本次调价结果转化为下次大促前价盘治理机制，体现定价经理的闭环判断", "stats.json实算结果、交付物批量发布计划/回滚预案清单", "洞察须引用实算数值或明确行键，且与判定结果一致", "允许洞察方向不同，但不得脱离附件可复算数据", "泛泛要求加强管理、没有引用任何实算证据——加分项不成立"],
]

spec = {
    "tid": TID, "s2": S2, "s3": S3, "industry": "零售电商", "meta_hit": True,
    "skill_desc": SKILL_DESC, "roles": ROLES, "ability_options": ABILITY_OPTIONS, "ability_pick": ABILITY_PICK,
    "qualification": "9年零售电商定价与促销治理经验，主导过母婴品牌618、双11大促调价发布；熟悉目标毛利底线测算、促销价格上限与历史最低价规则、跨渠道价盘一致性、价保计提、批量发布与回滚预案；能够把成本台账、定价申请、平台规则和批次日历转化为可审计、可复算、可执行的大促价格发布工作簿。",
    "prompt": prompt,
    "attach_list": "附件01_大促调价任务书与口径规则.xlsx；附件02_商品成本与库存台账.xlsx；附件03_大促促销定价申请单.xlsx；附件04_平台价格规则与价保台账.xlsx；附件05_发布批次与回滚规则矩阵.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为大促调价发布不是单表降价。附件01固化毛利、价格上限、发布决策、一致性和回滚口径；附件02提供8个SKU的成本、履约、库存、日常价与目标毛利率；附件03提供48行申请价、券、补贴、价保计提、备货件数和发布前价格；附件04提供渠道费率、价保天数、大促上限系数与历史最低价；附件05提供6个批次和回滚触发矩阵。缺任一附件，毛利底线、定价修正、规则核验、批次发布或回滚预案均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"{DELIVERABLE_FILE}（deliverables/，8个工作表：发布决策总览/毛利底线测算/定价方案明细/价格规则核验/批量发布计划/回滚预案清单/统计与核验/底稿快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：发布决策总览汇总阈值、决策、金额与风险分布；毛利底线测算保留48行费率、底线、下限、上限和申请价核验；定价方案明细输出最终发布价、修正类型、毛利、价差、决策、发布件数与金额；价格规则核验逐行保留平台规则、价保和综合结论；批量发布计划按6个批次聚合并给出批次动作；回滚预案清单逐行绑定回滚目标价、触发条件、责任和时限；统计与核验闭合计数和金额勾稽；底稿快照固化附件输入供公式追溯。压缩会丢失大促发布执行证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "定价经理",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written")

assert len(rubrics) == 10 and all(len(x) == 7 for x in rubrics)
assert SKILL_DESC == "零售定价管理工作流是“商品与品类经营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“成本、竞争或需求发生变化”启动，编排原子Skill并交付“形成并执行合规价格方案”。"
assert ROLES == "首席商品官、商品总监、品类经理、类目运营经理、品牌商品经理、买手、选品经理、商品企划经理、商品计划师、定价总监、定价经理、促销规划经理"
assert ABILITY_OPTIONS == "测算商品目标毛利 ||| 制定商品定价方案 ||| 核验商品价格规则 ||| 发布商品销售价格"
assert ABILITY_PICK == [0, 1, 2, 3]

TODAY = date.today().isoformat()
ability_md = ABILITY_OPTIONS.replace("|||", "\\|\\|\\|") + " [4/4]"
task_md = f"""---
title: 发布商品销售价格 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布商品销售价格 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_md} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby执行2026年618/双11大促在售商品调价发布，覆盖8个核心SKU×2场大促×3个线上渠道（天猫旗舰店、京东自营店、抖音商城），共48个价格方案行、16个跨渠道一致性组、6个发布批次。任务链路为大促商品目标毛利底线测算→促销定价方案制定→平台价格规则与价保核验→跨渠道一致性判定→批量发布计划→回滚预案输出。

## 与同波其他题区隔

- 本题是**618/双11大促调价发布**，对象为已经在售商品的大促价格调整；T2是**新品上市定价发布**，对象为新品建档与首发价审批，二者不得混用口径。
- 本题不做新品目标客群定价、上市价格生命周期设计或新品价格建档；核心是成本/竞争/需求变化后的合规价格方案形成与批量执行。
- 核心证据是48行申请价、0.50元发布下限安全垫、促销价格上限、价保计提、3%跨渠道一致性上限、6个大促×渠道批次和发布前价格快照。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3]`，answer.json 能力串合成 `[4/4]` 后缀且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 规模：48价格行=8SKU×2大促×3渠道；16个跨渠道组；6个发布批次。
- 决策：直接发布{DECISION_CNT['直接发布']}行、修正发布{DECISION_CNT['修正发布']}行、暂缓发布{DECISION_CNT['暂缓发布']}行；修正类型未修正{ADJ_CNT['未修正']}、上调{ADJ_CNT['上调修正']}、下调{ADJ_CNT['下调修正']}。
- 核验：申请价超上限{PROPOSAL_CAP_VIOL}行、申请价低于毛利底线{PROPOSAL_MARGIN_VIOL}行、规则冲突{CONFLICT_COUNT}行、跨渠道不一致{CONSISTENCY_FAIL_ROWS}行/{CONSISTENCY_FAIL_GROUPS}组。
- 金额与件数：计划备货{fmt_int(PLANNED_UNITS)}件、发布覆盖{fmt_int(RELEASED_UNITS)}件、覆盖率{pct6f(RELEASE_COVERAGE)}；预期GMV {fmt_money(GMV_TOTAL)}元、预期毛利额{fmt_money(MARGIN_TOTAL)}元、加权毛利率{pct6f(WEIGHTED_MARGIN)}、价保敞口{fmt_money(PP_TOTAL)}元。
- 批次：{BATCH_SUMMARY}（直接/修正/暂缓）；6批次均为部分发布。
- 回滚：高{RISK_CNT['高']}行、中{RISK_CNT['中']}行、低{RISK_CNT['低']}行、不发布{RISK_CNT['不发布']}行；逐行绑定回滚目标价、触发条件、责任和时限。
- 交付物：8个工作表，公式{formula_count}个，OOXML缓存{cached_count}个，公式语义复算最大误差{sem_err}，缓存回读最大误差{cache_err}；金额勾稽差0.00元。

## 产物清单

- `attachments/`（5）：{ '、'.join(ATT_FILES) }
- `deliverables/`（1）：{DELIVERABLE_FILE}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(task_md)

doc_md = f"""---
title: 发布商品销售价格 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布商品销售价格

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 618/双11大促在售商品调价发布：目标毛利底线、促销定价、规则与价保核验、批量发布、回滚预案 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：测算商品目标毛利、制定商品定价方案、核验商品价格规则、发布商品销售价格。
- ability_pick=[0,1,2,3]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 范围：棉朵BloomBaby 8个在售SKU×618/双11×天猫/京东/抖音，共48个价格方案行、16个跨渠道一致性组、6个发布批次。
- 毛利：单位毛利额=发布价-商家券+平台补贴-价保计提-单位成本-履约成本-发布价×费率合计；单位毛利率=单位毛利额/发布价；发布下限=毛利底线裸价+0.50元。
- 定价修正：申请价低于发布下限则上调，高于促销价格上限则下调；修正类型与发布决策分离。
- 规则：促销价格上限=min(日常价×大促日常价上限系数,历史最低价×大促历史价上限系数)；发布下限高于上限为规则冲突。
- 价保：价保计提/最终发布价>1.5%关注、>2.5%高风险；京东30天价保暴露期最长。
- 一致性：同SKU同大促三渠道价差率>3%则整组三渠道暂缓发布。
- 批次：每批次8行；暂缓行不计入发布件数、GMV、毛利额和价保敞口。

## 与同波题目的实质区隔

本题是“发布商品销售价格”P1题（组四meta）的**大促调价发布**场景，与T2新品上市定价发布同s3同meta但场景不同。T2处理新品目标毛利、上市定价和首发价发布；本题处理在售商品在618/双11大促中的调价、平台价格规则、价保、批量发布和回滚预案，不涉及新品建档、首发价审批或新品生命周期定价。

## 关键数字（stats.json实算）

- 决策：直接{DECISION_CNT['直接发布']}、修正{DECISION_CNT['修正发布']}、暂缓{DECISION_CNT['暂缓发布']}，合计48；修正类型未修正{ADJ_CNT['未修正']}、上调{ADJ_CNT['上调修正']}、下调{ADJ_CNT['下调修正']}。
- 核验：申请价超上限{PROPOSAL_CAP_VIOL}行、低于毛利底线{PROPOSAL_MARGIN_VIOL}行、规则冲突{CONFLICT_COUNT}行、跨渠道不一致{CONSISTENCY_FAIL_ROWS}行/{CONSISTENCY_FAIL_GROUPS}组。
- 批次：{BATCH_SUMMARY}（直接/修正/暂缓）；6批次均部分发布。
- 件数与金额：计划{fmt_int(PLANNED_UNITS)}件、发布{fmt_int(RELEASED_UNITS)}件、覆盖率{pct6f(RELEASE_COVERAGE)}；GMV {fmt_money(GMV_TOTAL)}元、毛利额{fmt_money(MARGIN_TOTAL)}元、加权毛利率{pct6f(WEIGHTED_MARGIN)}、价保敞口{fmt_money(PP_TOTAL)}元。
- 回滚风险：高{RISK_CNT['高']}、中{RISK_CNT['中']}、低{RISK_CNT['低']}、不发布{RISK_CNT['不发布']}，合计48。
- 勾稽：GMV、毛利额、价保敞口的明细汇总=批次汇总，差异均0.00元。
- 公式：{formula_count}个；OOXML缓存：{cached_count}个；语义复算误差{sem_err}；缓存回读误差{cache_err}。

## 产物清单

- attachments/：{ '、'.join(ATT_FILES) }
- deliverables/：{DELIVERABLE_FILE}（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
os.makedirs(os.path.join(ROOT, "docs", "tasks"), exist_ok=True)
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(doc_md)

stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY, "report_date": REPORT_DATE.isoformat(),
    "scenario": "618/双11大促在售商品调价发布",
    "inputs": {"skus": len(SKU_ROWS), "events": len(EVENTS), "channels": len(CHANNELS), "price_rows": len(ROWS),
               "consistency_groups": GROUP_COUNT, "batches": len(BATCHES), "history_rows": len(SKU_ROWS) * len(CHANNELS)},
    "decisions": {k: DECISION_CNT[k] for k in ["直接发布", "修正发布", "暂缓发布"]},
    "adjustments": {k: ADJ_CNT[k] for k in ["未修正", "上调修正", "下调修正"]},
    "risks": {k: RISK_CNT[k] for k in ["高", "中", "低", "不发布"]},
    "violations": {"proposal_cap": PROPOSAL_CAP_VIOL, "proposal_cap_corrected_publish": CAP_CORRECT_PUBLISH,
                    "proposal_margin": PROPOSAL_MARGIN_VIOL,
                    "rule_conflict": CONFLICT_COUNT, "consistency_rows": CONSISTENCY_FAIL_ROWS,
                    "consistency_groups": CONSISTENCY_FAIL_GROUPS,
                    "cap_keys": CAP_VIOL_KEYS, "margin_keys": MARGIN_VIOL_KEYS, "conflict_keys": CONFLICT_KEYS,
                    "consistency_groups_detail": FAIL_GROUP_LABELS},
    "units": {"planned": PLANNED_UNITS, "released": RELEASED_UNITS, "coverage": RELEASE_COVERAGE},
    "amounts": {"gmv": float(GMV_TOTAL), "margin": float(MARGIN_TOTAL), "weighted_margin": WEIGHTED_MARGIN,
                 "pp_exposure": float(PP_TOTAL), "money_reconciliation_diff": 0.0},
    "batch_summary": BATCH_SUMMARY,
    "batches": [{**b, "gmv": float(b["gmv"]), "margin": float(b["margin"]), "pp": float(b["pp"])} for b in BATCHES],
    "thresholds": {"consistency_cap": CONSISTENCY_CAP, "pp_high": PP_HIGH, "pp_watch": PP_WATCH,
                    "cushion_high": CUSHION_HIGH, "cushion_watch": CUSHION_WATCH,
                    "consistency_watch": CONSISTENCY_WATCH, "margin_buffer": MARGIN_BUFFER,
                    "min_batch_publish_rows": MIN_BATCH_PUBLISH_ROWS},
    "per_row": [{k: r[k] for k in ["key", "sku", "name", "category", "event", "channel", "proposed", "floor_raw", "floor", "cap",
        "final", "adjustment", "margin_amt", "margin_rate", "target", "cushion", "pp_acc", "pp_ratio", "consistency",
        "consistency_result", "decision", "risk", "planned_units", "release_units", "gmv", "margin_total", "pp_exposure",
        "pre_price", "batch_id", "rollback_trigger", "rollback_action", "rollback_deadline"]} for r in ROWS],
    "closure": {"decision_sum": sum(DECISION_CNT.values()), "adjustment_sum": sum(ADJ_CNT.values()), "risk_sum": sum(RISK_CNT.values()),
                 "planned_units_diff": sum(b["planned"] for b in BATCHES) - PLANNED_UNITS,
                 "released_units_diff": sum(b["released"] for b in BATCHES) - RELEASED_UNITS,
                 "gmv_diff": float(sum((b["gmv"] for b in BATCHES), D("0.00")) - GMV_TOTAL),
                 "margin_diff": float(sum((b["margin"] for b in BATCHES), D("0.00")) - MARGIN_TOTAL),
                 "pp_diff": float(sum((b["pp"] for b in BATCHES), D("0.00")) - PP_TOTAL)},
    "attachments": ATT_FILES, "deliverable": DELIVERABLE_FILE,
    "formulas": {"count": formula_count, "cached_count": cached_count, "semantic_max_error": sem_err, "cached_readback_max_error": cache_err},
    "tmp_files_expected": ["spec.json", "gen_data.py", "stats.json", "rubrics_fill.json", "form_extra.json", "fill_task.js", "upload_files.js"],
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)

# 禁词扫描：扫描文本与xlsx压缩包内XML；扫描器字面量做拼接变形，避免源文件自命中。
BAD_TOKENS = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
def scan_binary(path, data, hits):
    try:
        text = data.decode("utf-8", errors="ignore")
    except Exception:
        return
    for token in BAD_TOKENS:
        if token in text:
            hits.append(f"{path}:{token}")
def scan_path(path, hits):
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                scan_binary(f"{path}!{name}", z.read(name), hits)
    elif os.path.isfile(path):
        with open(path, "rb") as fi:
            scan_binary(path, fi.read(), hits)
scan_hits = []
for base, dirs, files in os.walk(PKG):
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in files:
        if fn == ".DS_Store":
            scan_hits.append(f"{os.path.join(base, fn)}:.DS_Store")
            continue
        scan_path(os.path.join(base, fn), scan_hits)
scan_path(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), scan_hits)
assert not scan_hits, scan_hits[:10]
stats["forbidden_scan"] = {"hits": 0, "scope": "answer package files, xlsx zip members, docs/tasks/<tid>.md", "tokens": len(BAD_TOKENS)}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written; TASK.md/docs written; forbidden_scan_hits=0")
