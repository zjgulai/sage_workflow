#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488291303222 预测区域即时订单量-变体A（棉朵BloomBaby 3城12分区·常规周末即时零售订单量预测）。"""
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

TID = "7709037488291303222"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FORECAST_START = date(2026, 12, 4)      # 周五；7天窗口覆盖周六/周日
FC_DAYS = 7
HOURS = list(range(8, 24))             # 8..23 共16个小时档
CATS = ["奶粉应急装", "纸尿裤", "湿巾", "婴幼儿洗护", "辅食"]
HIST_WEEKS = 8                          # 同星期几基准周数
BASE_DAILY = 460.0                       # scale=1.0 分区周一基准日订单量
RIDER_PIECE_CAP = 12                     # 骑手小时件量产能（件/骑手·小时）
GAP_MID, GAP_SEVERE = 1.0, 3.0           # 峰值缺口骑手数分档界：>0轻度 ≥1中度 ≥3严重
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def dt(s): return date.fromisoformat(s)
def norm6(weights):
    """权重归一化为6位小数且合计恰为1.000000（残差并入最大项）。"""
    ds = [D(w) for w in weights]
    tot = sum(ds)
    qs = [(d / tot).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP) for d in ds]
    resid = Decimal("1.000000") - sum(qs)
    imax = max(range(len(qs)), key=lambda i: qs[i])
    qs[imax] += resid
    assert sum(qs) == Decimal("1.000000"), (weights, qs)
    return [float(q) for q in qs]

# ---------- 预测窗口与主数据 ----------
FORECAST_DATES = [FORECAST_START + timedelta(days=i) for i in range(FC_DAYS)]
assert any(d.isoweekday() in (6, 7) for d in FORECAST_DATES)
WD_NAME = {1: "周一", 2: "周二", 3: "周三", 4: "周四", 5: "周五", 6: "周六", 7: "周日"}
WF = {1: 0.90, 2: 0.88, 3: 0.92, 4: 0.97, 5: 1.15, 6: 1.40, 7: 1.32}   # 同星期几日量系数

# 分区：id,城市,分区名,所属区县,门店数,人口密度万人/km2,营业开始,营业结束,取消率,单均件数,规模系数
ZONES = [
 ("SH-01","上海市","五角场店群","杨浦区五角场",3,2.8,8,23,0.045,2.6,1.15),
 ("SH-02","上海市","徐家汇店群","徐汇区徐家汇",3,2.6,8,23,0.050,2.4,1.10),
 ("SH-03","上海市","静安寺店群","静安区静安寺",2,2.4,8,23,0.055,2.5,1.08),
 ("SH-04","上海市","陆家嘴店群","浦东新区陆家嘴",2,2.2,8,23,0.040,2.3,1.00),
 ("HZ-01","杭州市","西湖银泰店群","西湖区文三路",2,2.0,9,22,0.050,2.4,0.90),
 ("HZ-02","杭州市","滨江星光店群","滨江区江南大道",2,1.9,8,23,0.060,2.5,0.85),
 ("HZ-03","杭州市","萧山万象汇店群","萧山区市心北路",2,1.6,9,22,0.065,2.6,0.72),
 ("HZ-04","杭州市","未来科技城店群","余杭区文一西路",1,1.4,9,21,0.070,2.2,0.68),
 ("NJ-01","南京市","新街口店群","玄武区中山东路",3,2.5,8,23,0.050,2.4,1.08),
 ("NJ-02","南京市","河西店群","建邺区江东中路",2,2.1,8,23,0.055,2.5,0.95),
 ("NJ-03","南京市","金鹰店群","江宁区东山街道",2,1.7,9,22,0.060,2.6,0.85),
 ("NJ-04","南京市","仙林店群","栖霞区仙林大道",1,1.5,9,21,0.070,2.3,0.75),
]
# 品类基准权重（分区×5类，归一化前）
CAT_BASE = {
 "SH-01":[28,24,14,18,16],"SH-02":[26,25,15,18,16],"SH-03":[25,25,15,19,17],"SH-04":[24,26,15,19,16],
 "HZ-01":[26,24,15,19,16],"HZ-02":[25,25,15,19,16],"HZ-03":[24,26,16,18,16],"HZ-04":[22,27,17,18,16],
 "NJ-01":[27,24,14,19,16],"NJ-02":[25,25,15,19,16],"NJ-03":[24,26,16,18,16],"NJ-04":[23,27,16,18,16],
}
CAT_DAY_WKDY = [1.02, 0.98, 1.00, 1.00, 0.97]   # 工作日品类日调系数（奶粉/纸尿/湿巾/洗护/辅食）
CAT_DAY_WKND = [0.95, 1.08, 1.00, 1.00, 1.10]   # 周末品类日调系数
# 活动与天气日历（预测窗口7天）
CAL = {
 date(2026,12,4):(5,"周五","常规日",1.00,"晴",1.00),
 date(2026,12,5):(6,"周六","周末会员日",1.08,"晴",1.00),
 date(2026,12,6):(7,"周日","直播专场",1.12,"多云",0.98),
 date(2026,12,7):(1,"周一","常规日",1.00,"小雨",0.95),
 date(2026,12,8):(2,"周二","常规日",1.00,"阴",1.00),
 date(2026,12,9):(3,"周三","品类日",1.05,"晴",1.00),
 date(2026,12,10):(4,"周四","常规日",1.00,"晴转多云",1.00),
}
assert set(CAL) == set(FORECAST_DATES)
for d in FORECAST_DATES:
    assert CAL[d][0] == d.isoweekday()

# 小时分布原始权重（8..23）与骑手供给系数
PROF_WKDY = {8:3,9:5,10:7,11:9,12:10,13:9,14:7,15:7,16:8,17:10,18:11,19:10,20:8,21:6,22:4,23:2}
PROF_WKND = {8:2,9:4,10:6,11:8,12:9,13:8,14:6,15:6,16:7,17:9,18:11,19:12,20:12,21:10,22:6,23:3}
SUP_WKDY  = {8:.45,9:.75,10:.95,11:1.15,12:1.25,13:1.15,14:.95,15:.9,16:1.0,17:1.2,18:1.45,19:1.5,20:1.35,21:1.1,22:.7,23:.4}
SUP_WKND  = {8:.4,9:.6,10:.8,11:1.0,12:1.1,13:1.0,14:.85,15:.85,16:.95,17:1.15,18:1.5,19:1.6,20:1.65,21:1.5,22:1.0,23:.5}
# 各分区基准在岗骑手数（分区×星期几×小时档供给矩阵的分区基数）
RIDERS_MAP = {"SH-01":8,"SH-02":8,"SH-03":7,"SH-04":8,"HZ-01":7,"HZ-02":7,"HZ-03":6,
              "HZ-04":6,"NJ-01":9,"NJ-02":8,"NJ-03":7,"NJ-04":8}

def wtype(w): return "WKND" if w in (6, 7) else "WKDY"

# ---------- 历史日订单（672行=12分区×7星期几×8周） ----------
HIST = {}
for zi, z in enumerate(ZONES):
    zid, sc = z[0], z[10]
    for w in range(1, 8):
        for k in range(1, HIST_WEEKS + 1):
            noise = ((zi * 11 + w * 5 + k * 7) % 9 - 4) * 0.02
            HIST[(zid, w, k)] = int(round(BASE_DAILY * sc * WF[w] * (1 + noise)))
BASELINE = {(zid, w): sum(HIST[(zid, w, k)] for k in range(1, HIST_WEEKS + 1)) / HIST_WEEKS
            for z in ZONES for zid in [z[0]] for w in range(1, 8)}
assert all(v > 0 for v in BASELINE.values())

# ---------- 小时占比 / 品类占比 / 骑手供给矩阵（各84行=12×7星期几） ----------
def in_hours(z, h): return z[6] <= h <= z[7]
SHARE, MIX, SUPPLY, RIDERS = {}, {}, {}, {}
# 打烊时段机动值守人数：每分区按打烊先后取1/2/3名，保证各打烊时段gap互异
SKEL = {}
for z in ZONES:
    closed = [h for h in HOURS if not in_hours(z, h)]
    SKEL[z[0]] = {h: 1 + i for i, h in enumerate(closed)}
for zi, z in enumerate(ZONES):
    zid = z[0]
    riders = RIDERS_MAP[zid]
    RIDERS[zid] = riders
    for w in range(1, 8):
        wt = wtype(w)
        prof = PROF_WKND if wt == "WKND" else PROF_WKDY
        raw = []
        for i, h in enumerate(HOURS):
            if not in_hours(z, h):
                raw.append(0.0)
            else:
                jit = 1 + ((zi * 37 + w * 11 + h * 13) % 23 - 11) * 0.005
                raw.append(prof[h] * jit)
        SHARE[(zid, w)] = norm6(raw)
        day_adj = CAT_DAY_WKND if wt == "WKND" else CAT_DAY_WKDY
        mraw = [CAT_BASE[zid][c] * day_adj[c] * (1 + ((zi * 7 + w * 3 + c * 11) % 7 - 3) * 0.01)
                for c in range(5)]
        MIX[(zid, w)] = norm6(mraw)
        sup_prof = SUP_WKND if wt == "WKND" else SUP_WKDY
        srow = []
        for i, h in enumerate(HOURS):
            if not in_hours(z, h):
                # 营业时段外保留1-3名机动骑手值守（按打烊顺序取值，保证各时段互异）
                srow.append(SKEL[zid][h])
            else:
                jit = 1 + ((zi * 41 + w * 13 + h * 17) % 29 - 14) * 0.005
                srow.append(max(1, int(round(riders * sup_prof[h] * jit))))
        SUPPLY[(zid, w)] = srow

# ---------- 分区×预测日 预测计算（84行，行序=分区主序×日期序） ----------
ZD = []
for zi, z in enumerate(ZONES):
    zid = z[0]
    for di, d in enumerate(FORECAST_DATES):
        w = d.isoweekday()
        iso, wname, act_name, act, weather, wfac = CAL[d]
        base = BASELINE[(zid, w)]
        pd_ = base * act * wfac
        hours_pred = [pd_ * s for s in SHARE[(zid, w)]]
        cats_pred = [pd_ * m for m in MIX[(zid, w)]]
        gaps = [hp * (1 - z[8]) * z[9] / RIDER_PIECE_CAP - s
                for hp, s in zip(hours_pred, SUPPLY[(zid, w)])]
        peak_i = max(range(len(gaps)), key=lambda i: gaps[i])
        rec = dict(zone=zid, city=z[1], zname=z[2], district=z[3], date=d, wd=w, wd_name=wname,
                   act_name=act_name, weather=weather, baseline=base, act=act, wfac=wfac,
                   pred=pd_, cats=cats_pred, hours=hours_pred, gaps=gaps,
                   cancel=z[8], items=z[9], open=z[6], close=z[7],
                   supply=SUPPLY[(zid, w)], row=4 + zi * FC_DAYS + di)
        rec["peak_gap"] = gaps[peak_i]
        rec["peak_hour"] = HOURS[peak_i]
        rec["gap_slots"] = sum(1 for g in gaps if g > 0)
        rec["net_gap"] = sum(gaps)
        rec["demand_rh"] = pd_ * (1 - z[8]) * z[9] / RIDER_PIECE_CAP
        rec["supply_rh"] = float(sum(rec["supply"]))
        rec["util"] = rec["demand_rh"] / rec["supply_rh"] if rec["supply_rh"] > 0 else 0.0
        rec["peak_eq"] = rec["peak_gap"] * RIDER_PIECE_CAP / z[9]
        rec["pieces"] = pd_ * z[9]
        ZD.append(rec)
assert len(ZD) == 84

# ---------- 分区级汇总与增援判定 ----------
ZSUM = []
for zi, z in enumerate(ZONES):
    zid = z[0]
    recs = [r for r in ZD if r["zone"] == zid]
    assert len(recs) == FC_DAYS
    peak_rec = max(recs, key=lambda r: r["peak_gap"])
    zone_peak = peak_rec["peak_gap"]
    if zone_peak >= GAP_SEVERE: grade = "严重缺口"
    elif zone_peak >= GAP_MID: grade = "中度缺口"
    elif zone_peak > 0: grade = "轻度缺口"
    else: grade = "无缺口"
    # 同城运力富余分区：同一预测日同时段 margin=supply-demand 最大的前2个
    donors = []
    if grade != "无缺口":
        margins = []
        for z2 in ZONES:
            if z2[1] != z[1] or z2[0] == zid:
                continue
            r2 = next(r for r in ZD if r["zone"] == z2[0] and r["date"] == peak_rec["date"])
            hi = HOURS.index(peak_rec["peak_hour"])
            marg = r2["supply"][hi] - r2["hours"][hi] * (1 - z2[8]) * z2[9] / RIDER_PIECE_CAP
            margins.append((marg, z2[0]))
        margins.sort(key=lambda t: (-t[0], t[1]))
        donors = [m[1] for m in margins if m[0] > 0][:2]
    zrow = dict(zone=zid, city=z[1], name=z[2], recs=recs, peak_rec=peak_rec,
                zone_peak=zone_peak, grade=grade, donors=donors,
                total_orders=sum(r["pred"] for r in recs),
                total_pieces=sum(r["pieces"] for r in recs),
                gap_slots=sum(r["gap_slots"] for r in recs),
                net_gap=sum(r["net_gap"] for r in recs))
    ZSUM.append(zrow)

# ---------- 汇总与断言 ----------
CNT_GRADE = Counter(z["grade"] for z in ZSUM)
CNT_WD = Counter()
for r in ZD:
    CNT_WD[r["wd"]] += r["pred"]
CAT_TOT = [sum(r["cats"][c] for r in ZD) for c in range(5)]
GRAND_ORDERS = sum(r["pred"] for r in ZD)
GRAND_PIECES = sum(r["pieces"] for r in ZD)
TOTAL_DEMAND_RH = sum(r["demand_rh"] for r in ZD)
TOTAL_SUPPLY_RH = sum(r["supply_rh"] for r in ZD)
# 峰值预测日（全网订单量最大日）
day_tot = {}
for r in ZD:
    day_tot[r["date"]] = day_tot.get(r["date"], 0.0) + r["pred"]
PEAK_DATE = max(day_tot, key=lambda d: day_tot[d])
# 断言：计数闭合
assert len(ZD) == 84 and len(ZONES) == 12 and len(FORECAST_DATES) == 7
assert len(HIST) == 12 * 7 * HIST_WEEKS == 672
assert all(abs(sum(SHARE[k]) - 1) < 1e-9 for k in SHARE)
assert all(abs(sum(MIX[k]) - 1) < 1e-9 for k in MIX)
assert sum(CNT_GRADE.values()) == 12
# 断言：判定边界安全（缺口分档界、>0界、ROUND .5界、argmax唯一）
for z in ZSUM:
    p = z["zone_peak"]
    for b in (GAP_MID, GAP_SEVERE):
        assert abs(p - b) > 0.15, (z["zone"], p, b)
    assert abs(p) > 0.05, (z["zone"], p)
    if p > 0:  # 增援骑手数=MAX(1,ROUND(p,0))，仅正缺口需避开.5边界
        frac = p - int(p)
        assert abs(frac - 0.5) > 0.05 and abs(frac + 0.5) > 0.05, (z["zone"], p)
for r in ZD:
    sg = sorted(r["gaps"], reverse=True)
    assert sg[0] - sg[1] > 1e-6, (r["zone"], r["date"], sg[:2])
    assert r["supply_rh"] > 0
# 分区峰值日唯一
for z in ZSUM:
    peaks = sorted((r["peak_gap"] for r in z["recs"]), reverse=True)
    assert peaks[0] - peaks[1] > 1e-6, (z["zone"], peaks[:2])
# 勾稽：日级品类合计=预测日订单量；小时合计=预测日订单量
for r in ZD:
    assert abs(sum(r["cats"]) - r["pred"]) < 1e-6
    assert abs(sum(r["hours"]) - r["pred"]) < 1e-4
print("zone_days=84 hist=672 zones=12 days=7 hours=16 cats=5")
print("grand_orders=%.2f grand_pieces=%.2f peak_date=%s" % (GRAND_ORDERS, GRAND_PIECES, PEAK_DATE))
print("weekday_orders:", {WD_NAME[k]: round(v, 1) for k, v in sorted(CNT_WD.items())})
print("cat_totals:", [round(v, 1) for v in CAT_TOT])
print("grades:", dict(CNT_GRADE), "gap_slots=", sum(r["gap_slots"] for r in ZD),
      "net_gap_rh=%.1f" % sum(r["net_gap"] for r in ZD))
print("util_overall=%.6f demand_rh=%.1f supply_rh=%.1f" % (TOTAL_DEMAND_RH / TOTAL_SUPPLY_RH, TOTAL_DEMAND_RH, TOTAL_SUPPLY_RH))
for z in ZSUM:
    print(z["zone"], z["city"], "peak=%.3f" % z["zone_peak"], z["grade"],
          "orders=%.0f" % z["total_orders"], "donors=", z["donors"])

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM1, NUM2, PCT6, INT, INTG = '0.0', '0.00', '0.000000%', '#,##0', '0.000000'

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

# ---------- 增援建议文本（确定性生成） ----------
GRADE_ORDER = {"严重缺口":0,"中度缺口":1,"轻度缺口":2,"无缺口":3}
for z in ZSUM:
    zi = [i for i,zz in enumerate(ZONES) if zz[0]==z["zone"]][0]
    items = ZONES[zi][9]
    p = z["zone_peak"]; pr = z["peak_rec"]
    z["items"] = items
    z["suggest_riders"] = 0 if p <= 0 else max(1, int(D(repr(p)).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
    z["peak_eq"] = "—" if p <= 0 else p * RIDER_PIECE_CAP / items
    ds, hh = pr["date"].isoformat(), f"{pr['peak_hour']}:00档"
    if z["grade"] == "无缺口":
        z["donor_text"] = "—"
        z["suggestion"] = (f"未来7天峰值缺口{p:.2f}名≤0，运力供给覆盖预测需求；"
                           f"维持现排班，关注{ds}{hh}负荷变化。")
        z["owner"], z["deadline"] = "分区调度员", "常规排班复核"
    else:
        src = "、".join(z["donors"]) if z["donors"] else "平台跨区机动池"
        z["donor_text"] = src
        n = z["suggest_riders"]
        if z["grade"] == "严重缺口":
            z["suggestion"] = (f"严重缺口：{ds}{hh}峰值缺口{p:.2f}名骑手，超严重线{GAP_SEVERE:.2f}名；"
                               f"建议从{src}调拨{n}名骑手并提前30分钟集结，{ds}前完成跨区调度，必要时启用平台溢出池。")
            z["owner"], z["deadline"] = "配送运营经理", "峰值日前1天17:00前完成调拨"
        elif z["grade"] == "中度缺口":
            z["suggestion"] = (f"中度缺口：{ds}{hh}峰值缺口{p:.2f}名骑手；"
                               f"建议从{src}调拨{n}名骑手支援{hh}，并关注前后1小时衔接。")
            z["owner"], z["deadline"] = "配送运营经理", "峰值日前1天17:00前完成调拨"
        else:
            z["suggestion"] = (f"轻度缺口：{ds}{hh}峰值缺口{p:.2f}名骑手；"
                               f"建议{src}保留{n}名机动骑手覆盖{hh}，持续观察。")
            z["owner"], z["deadline"] = "分区调度员", "峰值日12:00前确认机动池"

# ---------- attachments ----------
# 附件01：预测任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预测任务书",f"{ENTITY} · 区域即时订单量预测任务书",["项目","内容"],[
 ["预测主体",f"{COMPANY}（品牌：{ENTITY}）即时零售配送网络"],
 ["预测对象",f"上海/杭州/南京3城12个即时配送分区，未来7天（{FORECAST_START.isoformat()}至{FORECAST_DATES[-1].isoformat()}）"
            "奶粉应急装、纸尿裤、湿巾、婴幼儿洗护、辅食5类商品的小时级订单量"],
 ["预测性质","常规周末即时零售订单量预测（日常活动与天气口径）；预测窗口覆盖一个周末"],
 ["历史窗口","近8周同星期几日订单量+同星期几小时订单占比+同星期几品类结构占比"],
 ["运力输入","分区骑手排班供给矩阵（分区×星期几×小时档在岗骑手数）"],
 ["输出","区域即时订单量预测与运力缺口报告.xlsx"],
 ["范围区隔","本题为常规周末与日常活动预测；双12大促峰值专项（异常日剔除、大促系数、双口径缺口、置信区间）不在本题范围"],
 ["平台能力选项数量/顺序以领取时为准","领题后按tmp/form_extra.json索引核对"]],[30,110])
sheet_table(wb,"口径与参数",f"{ENTITY} · 预测口径与参数",["口径项","规则","说明"],[
 ["预测窗口",f"{FORECAST_START.isoformat()}至{FORECAST_DATES[-1].isoformat()}共{FC_DAYS}天；小时档08:00-23:00共{len(HOURS)}档","首尾日均为整点档，档内订单视为该小时发生"],
 ["同星期几基准",f"预测日基线=该分区同星期几近{HIST_WEEKS}周日订单量均值","周次1=预测日前最近一个同星期几，8=最早；不用统一自然月"],
 ["预测公式","预测日订单量=同星期几基准×活动系数×天气系数","活动系数/天气系数逐日给定，默认1.00"],
 ["小时订单量","小时订单量=预测日订单量×同星期几小时订单占比","占比按分区×星期几给定且归一化合计=1"],
 ["品类订单量","品类日订单量=预测日订单量×同星期几品类占比","占比按分区×星期几给定，全日一致；5类合计=预测日订单量"],
 ["骑手运力需求","小时需求骑手数=小时订单量×(1-历史取消率)×单均件数÷12","12为骑手小时件量产能（件/骑手·小时）；取消率与单均件数按分区给定"],
 ["在岗供给","分区×星期几×小时档骑手排班数","营业时段外保留1-3名机动骑手值守；门店打烊时段需求为0"],
 ["日均运力利用率","当日需求骑手时÷当日供给骑手时","需求骑手时=预测日订单量×(1-取消率)×单均件数÷12"],
 ["精度口径","订单量/件量保留1位小数显示，系数保留2位，占比6位小数，骑手数2位小数","底层计算全精度，不四舍五入中间值"],
 ["勾稽要求","分区日预测=小时合计=品类合计；分区合计=全网合计","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"阈值与分档",f"{ENTITY} · 缺口分档与增援规则",["项目","阈值/界值","判定规则"],[
 ["小时运力缺口","需求骑手数-在岗骑手数",">0为缺口时段；≤0为富余时段"],
 ["峰值缺口骑手数","当日各小时缺口最大值","按未来7天取分区级峰值"],
 ["缺口时段数","缺口>0的小数目数","按分区×预测日统计"],
 ["轻度缺口","峰值缺口骑手数>0且<1.00","建议机动值守"],
 ["中度缺口","峰值缺口骑手数≥1.00且<3.00","建议同城调拨"],
 ["严重缺口","峰值缺口骑手数≥3.00","建议优先跨区调度+平台溢出池"],
 ["无缺口","峰值缺口骑手数≤0","维持现排班"],
 ["建议增援骑手数","MAX(1,ROUND(峰值缺口骑手数,0))","仅缺口分区给出；无缺口为0"],
 ["增援来源","同城且同时段运力富余（margin>0）的分区，取前2名","无同城富余时启用平台跨区机动池"],
 ["结论优先级","严重缺口→中度缺口→轻度缺口→无缺口","互斥分类，按峰值缺口骑手数判定"]],
 [22,44,72])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["分区日预测","12分区×7天=84行","逐项判定=84行"],
 ["小时级预测","84行×16小时档","小时合计=预测日订单量"],
 ["历史日订单快照","12分区×7星期几×8周=672行","每分区每星期几恰8条"],
 ["占比矩阵","小时占比/品类占比/骑手供给各12×7=84行","各行合计=1（占比）或≥0（供给）"],
 ["活动日历","预测窗口7天=7行","逐日系数齐全"],
 ["缺口等级","严重/中度/轻度/无缺口四档","合计=12分区"],
 ["勾稽","日级品类合计=预测日订单量；小时合计=预测日订单量；分区合计=全网合计","差异=0"]],
 [18,44,44])
wb.save(os.path.join(ATT,"附件01_预测任务书与口径规则.xlsx"))

# 附件02：分区与门店台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"分区台账",f"{ENTITY} · 12个即时配送分区台账",
 ["分区ID","城市","分区名","所属区县","门店数","社区人口密度(万人/km²)","营业开始(时)","营业结束(时)","历史取消率","单均件数"],
 [[z[0],z[1],z[2],z[3],z[4],z[5],z[6],z[7],z[8],z[9]] for z in ZONES],
 [12,10,18,20,10,18,12,12,12,10],{5:"#,##0",6:"0.0",7:"#,##0",8:"#,##0",9:"0.00%",10:"0.0"},
 ["历史取消率=近8周该分区订单取消率；单均件数=该分区订单平均商品件数；营业时段外保留机动骑手值守。"])
sheet_table(wb,"商品类目",f"{ENTITY} · 预测商品类目",["类目","说明"],[
 [c,"即时零售高频母婴品类"] for c in CATS],
 [16,80])
sheet_table(wb,"口径说明",f"{ENTITY} · 分区台账口径",["字段","说明"],[
 ["分区ID","上海SH-/杭州HZ-/南京NJ-前缀+两位序号，全市共12个即时配送分区"],
 ["社区人口密度","分区覆盖社区常住人口密度（万人/km²），用于分区量级参考"],
 ["营业开始/结束","该分区门店整体营业时段（整点）；时段外订单需求为0，骑手保留机动值守"],
 ["历史取消率","近8周该分区订单取消率，用于运力需求折算"],
 ["单均件数","该分区订单平均包含商品件数，用于件量口径折算骑手需求"]],
 [22,110])
wb.save(os.path.join(ATT,"附件02_分区与门店台账.xlsx"))

# 附件03：历史订单与结构占比
wb=openpyxl.Workbook(); wb.remove(wb.active)
hist_rows=[]
for z in ZONES:
    zid=z[0]
    for w in range(1,8):
        for k in range(1,HIST_WEEKS+1):
            hist_rows.append([zid,w,WD_NAME[w],k,HIST[(zid,w,k)]])
sheet_table(wb,"日订单量",f"{ENTITY} · 近8周同星期几日订单量（{len(hist_rows)}行）",
 ["分区ID","星期ISO","星期","周次","日订单量"],hist_rows,
 [12,10,10,10,12],{2:"#,##0",3:"#,##0",4:"#,##0",5:"#,##0"},
 ["周次1=预测日前最近一个同星期几，8=最早；日订单量为该分区该星期几当日全部5类商品订单合计（单）。"])
share_rows=[[f"{z[0]}|{w}"]+SHARE[(z[0],w)] for z in ZONES for w in range(1,8)]
sheet_table(wb,"小时占比",f"{ENTITY} · 同星期几小时订单占比（{len(share_rows)}行）",
 ["键(分区|星期几)"]+[f"{h}:00" for h in HOURS],share_rows,
 [16]+[8]*16,{j:"0.000000" for j in range(2,18)},
 ["键格式=分区ID|星期ISO；占比为近8周该分区该星期几各小时订单量占当日合计比例，归一化合计=1；营业时段外为0。"])
mix_rows=[[f"{z[0]}|{w}"]+MIX[(z[0],w)] for z in ZONES for w in range(1,8)]
sheet_table(wb,"品类占比",f"{ENTITY} · 同星期几品类结构占比（{len(mix_rows)}行）",
 ["键(分区|星期几)"]+CATS,mix_rows,
 [16,12,10,8,14,10],{j:"0.000000" for j in range(2,7)},
 ["占比为近8周该分区该星期几各品类订单量占当日合计比例，归一化合计=1；全日一致。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 历史数据口径",["项目","说明"],[
 ["日订单量","分区×星期几×周次的日订单量合计，近8周同星期几基准的原始输入"],
 ["小时占比","同星期几各小时订单量占比，用于把日预测拆到小时档"],
 ["品类占比","同星期几5类商品订单量占比，用于日粒度品类拆分"],
 ["数据窗口","历史订单覆盖预测日前8周内全部同星期几日期"],
 ["精度","占比6位小数且每行合计恰为1；日订单量为整数"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_历史订单与小时分布.xlsx"))

# 附件04：活动与天气日历
wb=openpyxl.Workbook(); wb.remove(wb.active)
cal_rows=[[d,CAL[d][0],CAL[d][1],CAL[d][2],CAL[d][3],CAL[d][4],CAL[d][5]] for d in FORECAST_DATES]
sheet_table(wb,"活动与天气日历",f"{ENTITY} · 预测窗口活动与天气日历",
 ["预测日期","星期ISO","星期","活动名称","活动系数","天气","天气系数"],cal_rows,
 [14,10,10,14,10,12,10],{1:"yyyy-mm-dd",5:"0.00",7:"0.00"},
 ["活动系数与天气系数逐日给定；常规日默认1.00；系数为预测日订单量的乘性调整。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 日历口径",["项目","说明"],[
 ["活动系数","平台活动/品类日/直播等大盘活动对订单量的乘性系数，逐日给定"],
 ["天气系数","当日天气对即时零售订单量的乘性系数（如降雨抑制上门动线）"],
 ["合成口径","预测日订单量=同星期几基准×活动系数×天气系数，两系数相乘不互斥"],
 ["覆盖范围","仅预测窗口7天；历史窗口活动已含在日订单量中不再调整"]],
 [18,110])
wb.save(os.path.join(ATT,"附件04_活动与天气日历.xlsx"))

# 附件05：骑手排班与运力台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
rider_rows=[[f"{z[0]}|{w}"]+SUPPLY[(z[0],w)] for z in ZONES for w in range(1,8)]
sheet_table(wb,"骑手供给矩阵",f"{ENTITY} · 分区骑手供给矩阵（{len(rider_rows)}行）",
 ["键(分区|星期几)"]+[f"{h}:00" for h in HOURS],rider_rows,
 [16]+[8]*16,{j:"#,##0" for j in range(2,18)},
 ["键格式=分区ID|星期ISO；为预测日前既定排班的在岗骑手数（人），不随预测结果调整；营业时段外为机动值守1-3人。"])
sheet_table(wb,"运力参数",f"{ENTITY} · 骑手运力参数",["项目","数值","说明"],[
 ["骑手小时件量产能","12 件/骑手·小时","小时需求骑手数=需求件量÷12；与订单口径经单均件数换算"],
 ["取消率口径","按分区历史取消率","有效需求订单=订单量×(1-取消率)"],
 ["供给口径","分区×星期几×小时档在岗骑手数","排班既定，不预测不调整"],
 ["机动值守","营业时段外1-3人","门店打烊时段保留骨干骑手，需求为0形成富余"]],
 [24,18,80])
sheet_table(wb,"口径说明",f"{ENTITY} · 供给口径",["项目","说明"],[
 ["供给矩阵","84行=12分区×7星期几，每行16个小时档在岗骑手数"],
 ["与需求匹配","预测日按其星期几取对应供给行；小时档一一对应"],
 ["缺口定义","小时运力缺口=需求骑手数-在岗骑手数，正值为缺口"],
 ["精度","骑手数为整数（人）；需求骑手数为连续估算值"]],
 [18,110])
wb.save(os.path.join(ATT,"附件05_骑手排班与运力台账.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
# 预测说明快照行位（公式引用的唯一事实源）
N_HIST = len(hist_rows)                      # 672
CAL_SNAP = "'预测说明'!$A$17:$G$23"          # 日期..天气系数(7行)
ZONE_SNAP = "'预测说明'!$A$27:$J$38"         # 分区ID..单均件数(12行)
HIST_D = "'预测说明'!$E$42:$E$713"           # 日订单量
HIST_Z = "'预测说明'!$A$42:$A$713"           # 分区ID
HIST_W = "'预测说明'!$B$42:$B$713"           # 星期ISO
SHARE_SNAP = "'预测说明'!$A$717:$Q$800"      # 键+16小时占比(84行)
MIX_SNAP = "'预测说明'!$A$804:$F$887"        # 键+5品类占比(84行)
RIDER_SNAP = "'预测说明'!$A$891:$Q$974"      # 键+16小时供给(84行)
ZD_SHEET = "'分区日预测'"; HR_SHEET = "'小时级订单预测'"; GP_SHEET = "'运力缺口测算'"
OV_SHEET = "'预测结论总览'"; ZS_SHEET = "'分区增援建议'"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="预测结论总览"
ws.cell(1,1,f"{ENTITY} · 区域即时订单量预测与运力缺口报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"预测窗口开始日",FORECAST_START,"yyyy-mm-dd","预测窗口=开始日起连续7天，覆盖一个周末"),
 (4,"预测窗口结束日",FORECAST_DATES[-1],"yyyy-mm-dd","含周六/周日两个峰值日"),
 (5,"预测天数",FC_DAYS,INT,"7天"),
 (6,"分区数",len(ZONES),INT,"上海4+杭州4+南京4"),
 (7,"小时档数",len(HOURS),INT,"08:00-23:00共16个整点档"),
 (8,"商品类数",len(CATS),INT,"奶粉应急装/纸尿裤/湿巾/婴幼儿洗护/辅食"),
 (9,"同星期几基准周数",HIST_WEEKS,INT,"近8周同星期几日订单量均值"),
 (10,"骑手小时件量产能",RIDER_PIECE_CAP,NUM1,"件/骑手·小时；小时需求骑手数=需求件量÷本参数"),
 (11,"缺口中度界（峰值缺口骑手数）",GAP_MID,NUM2,"≥1.00且<3.00为中度缺口"),
 (12,"缺口严重界（峰值缺口骑手数）",GAP_SEVERE,NUM2,"≥3.00为严重缺口；>0且<1.00为轻度缺口"),
]
for row,label,val,fmt,note in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note).font=NF
for j,h in enumerate(["模块","结果","依据"],1): put(ws,19,j,h,bold=True,fill=HDR)
WEEKEND_ORDERS = sum(r["pred"] for r in ZD if r["wd"] in (6,7))
MAX_PRED_DAY = max(r["pred"] for r in ZD)
zone_totals = [z["total_orders"] for z in ZSUM]
import statistics
ZONE_TOT_SD = statistics.stdev(zone_totals)
TOTAL_SUGGEST = sum(z["suggest_riders"] for z in ZSUM)
CAT_SHARE = [t / GRAND_ORDERS for t in CAT_TOT]
overview=[
 ["预测分区日数",("=COUNTA('分区日预测'!$A$4:$A$87)",84),INT,"12分区×7天"],
 ["预测订单总量（单）",(f"=SUM({ZD_SHEET}!$H$4:$H$87)",GRAND_ORDERS),NUM1,"分区日预测合计"],
 ["预测总件数（件）",(f"=SUM({ZD_SHEET}!$O$4:$O$87)",GRAND_PIECES),NUM1,"订单量×单均件数"],
 ["日均预测订单（单/分区日）",("=B21/B20",GRAND_ORDERS/84),NUM1,"总量÷84"],
 ["峰值预测日订单量（单）",(f"=MAX({ZD_SHEET}!$H$4:$H$87)",MAX_PRED_DAY),NUM1,"单日单分区最大预测量"],
 ["周末两日订单占比",(f"=(SUMIF({ZD_SHEET}!$C$4:$C$87,6,{ZD_SHEET}!$H$4:$H$87)+SUMIF({ZD_SHEET}!$C$4:$C$87,7,{ZD_SHEET}!$H$4:$H$87))/B21",WEEKEND_ORDERS/GRAND_ORDERS),PCT6,"周六+周日÷总量"],
 ["有缺口分区数",("=B6-COUNTIF('分区增援建议'!$E$4:$E$15,\"无缺口\")",12-CNT_GRADE["无缺口"]),INT,"轻度+中度+严重"],
 ["严重缺口分区数",(f"=COUNTIF({ZS_SHEET}!$E$4:$E$15,\"严重缺口\")",CNT_GRADE["严重缺口"]),INT,"峰值缺口≥3.00名"],
 ["中度缺口分区数",(f"=COUNTIF({ZS_SHEET}!$E$4:$E$15,\"中度缺口\")",CNT_GRADE["中度缺口"]),INT,"1.00≤峰值缺口<3.00名"],
 ["轻度缺口分区数",(f"=COUNTIF({ZS_SHEET}!$E$4:$E$15,\"轻度缺口\")",CNT_GRADE["轻度缺口"]),INT,"0<峰值缺口<1.00名"],
 ["无缺口分区数",(f"=COUNTIF({ZS_SHEET}!$E$4:$E$15,\"无缺口\")",CNT_GRADE["无缺口"]),INT,"峰值缺口≤0"],
 ["缺口时段总数",(f"=SUM({GP_SHEET}!$Z$4:$Z$87)",sum(r["gap_slots"] for r in ZD)),INT,"缺口>0的小数目数合计"],
 ["建议增援骑手总数",(f"=SUM({ZS_SHEET}!$I$4:$I$15)",TOTAL_SUGGEST),"#,##0","缺口分区建议数合计"],
 ["全网日均运力利用率",(f"=SUM({GP_SHEET}!$AB$4:$AB$87)/SUM({GP_SHEET}!$AC$4:$AC$87)",TOTAL_DEMAND_RH/TOTAL_SUPPLY_RH),PCT6,"需求骑手时÷供给骑手时"],
 ["奶粉应急装订单占比",(f"=SUM({ZD_SHEET}!$I$4:$I$87)/B21",CAT_SHARE[0]),PCT6,"5类品类结构"],
 ["纸尿裤订单占比",(f"=SUM({ZD_SHEET}!$J$4:$J$87)/B21",CAT_SHARE[1]),PCT6,"5类品类结构"],
 ["湿巾订单占比",(f"=SUM({ZD_SHEET}!$K$4:$K$87)/B21",CAT_SHARE[2]),PCT6,"5类品类结构"],
 ["婴幼儿洗护订单占比",(f"=SUM({ZD_SHEET}!$L$4:$L$87)/B21",CAT_SHARE[3]),PCT6,"5类品类结构"],
 ["辅食订单占比",(f"=SUM({ZD_SHEET}!$M$4:$M$87)/B21",CAT_SHARE[4]),PCT6,"5类品类结构"],
 ["五类商品占比合计",("=B34+B35+B36+B37+B38",sum(CAT_SHARE)),PCT6,"应=100%"],
]
for i,row in enumerate(overview,20):
    put(ws,i,1,row[0])
    put(ws,i,2,row[1],fmt=row[2])
    put(ws,i,3,row[3]).font=NF
autowidth(ws,[30,16,56]); wrap_all(ws,1)

# 分区日预测
zd_fmts={2:"yyyy-mm-dd",3:"#,##0",5:NUM1,6:NUM2,7:NUM2,8:NUM1,9:NUM1,10:NUM1,11:NUM1,12:NUM1,13:NUM1,14:NUM2,15:NUM1}
zd_rows=[]
for r in ZD:
    zid,w,key = r["zone"], r["wd"], f'{r["zone"]}|{r["wd"]}'
    row=[zid,r["date"],w,r["city"],
      (f"=SUMIFS({HIST_D},{HIST_Z},$A{r['row']},{HIST_W},$C{r['row']})/COUNTIFS({HIST_Z},$A{r['row']},{HIST_W},$C{r['row']})",r["baseline"]),
      (f"=VLOOKUP($B{r['row']},{CAL_SNAP},5,FALSE)",r["act"]),
      (f"=VLOOKUP($B{r['row']},{CAL_SNAP},7,FALSE)",r["wfac"]),
      (f"=E{r['row']}*F{r['row']}*G{r['row']}",r["pred"])]
    for c in range(5):
        row.append((f"=H{r['row']}*VLOOKUP(\"{key}\",{MIX_SNAP},{2+c},FALSE)",r["cats"][c]))
    row += [(f"=ROUND(H{r['row']}-SUM(I{r['row']}:M{r['row']}),2)",0.0),
            (f"=H{r['row']}*VLOOKUP($A{r['row']},{ZONE_SNAP},10,FALSE)",r["pieces"])]
    zd_rows.append(row)
sheet_table(wb,"分区日预测",f"{ENTITY} · 分区×预测日订单量预测（84行=12分区×7天）",
 ["分区ID","预测日期","星期ISO","城市","基线日订单量(单)","活动系数","天气系数","预测日订单量(单)",
  "奶粉应急装(单)","纸尿裤(单)","湿巾(单)","婴幼儿洗护(单)","辅食(单)","品类勾稽差","预测件数(件)"],
 zd_rows,[12,14,10,10,14,10,10,14,12,10,8,14,8,10,12],zd_fmts,
 ["基线日订单量=该分区同星期几近8周日订单量均值；预测日订单量=基线×活动系数×天气系数；"
  "品类列=预测日订单量×同星期几品类占比；预测件数=预测日订单量×单均件数。"])

# 小时级订单预测
hr_fmts={2:"yyyy-mm-dd",3:"#,##0",5:NUM1,22:NUM2}
for _c in range(6,22): hr_fmts[_c]=NUM1
hr_rows=[]
for r in ZD:
    zid,w,key,row_i = r["zone"], r["wd"], f'{r["zone"]}|{r["wd"]}', r["row"]
    row=[zid,r["date"],w,r["city"],(f"={ZD_SHEET}!H{row_i}",r["pred"])]
    for i in range(16):
        row.append((f"=$E{row_i}*VLOOKUP(\"{key}\",{SHARE_SNAP},{2+i},FALSE)",r["hours"][i]))
    row.append((f"=ROUND(E{row_i}-SUM(F{row_i}:U{row_i}),2)",0.0))
    hr_rows.append(row)
ws=sheet_table(wb,"小时级订单预测",f"{ENTITY} · 小时级订单量预测（84行×16小时档）",
 ["分区ID","预测日期","星期ISO","城市","预测日订单量(单)"]+[f"{h}:00" for h in HOURS]+["日合计勾稽差"],
 hr_rows,[12,14,10,10,14]+[9]*16+[10],hr_fmts,
 ["小时订单量=预测日订单量×同星期几小时占比；日合计勾稽差=预测日订单量-小时合计，应=0。"])
for i,h in enumerate(HOURS,6): ws.cell(2,i,f"{h}:00")

# 运力缺口测算
gp_fmts={2:"yyyy-mm-dd",3:"#,##0",5:NUM1,6:PCT6,7:NUM1,24:NUM2,25:"#,##0",26:"#,##0",27:NUM2,28:NUM2,29:NUM2,30:PCT6,31:NUM1}
gp_rows=[]
for r in ZD:
    zid,w,key,row_i = r["zone"], r["wd"], f'{r["zone"]}|{r["wd"]}', r["row"]
    row=[zid,r["date"],w,r["city"],
      (f"={ZD_SHEET}!H{row_i}",r["pred"]),
      (f"=VLOOKUP($A{row_i},{ZONE_SNAP},9,FALSE)",r["cancel"]),
      (f"=VLOOKUP($A{row_i},{ZONE_SNAP},10,FALSE)",r["items"])]
    for i,h in enumerate(HOURS):
        hc = get_column_letter(6+i)   # 小时级订单预测 F..U
        row.append((f"={HR_SHEET}!{hc}{row_i}*(1-$F{row_i})*$G{row_i}/{OV_SHEET}!$B$10-VLOOKUP(\"{key}\",{RIDER_SNAP},{2+i},FALSE)",r["gaps"][i]))
    argmax = "+".join(f"IF({get_column_letter(8+i)}{row_i}=X{row_i},{h},0)" for i,h in enumerate(HOURS))
    cntpos  = "+".join(f"IF({get_column_letter(8+i)}{row_i}>0,1,0)" for i in range(16))
    supply_terms = ",".join(f"VLOOKUP(\"{key}\",{RIDER_SNAP},{2+i},FALSE)" for i in range(16))
    row += [
      (f"=MAX(H{row_i}:W{row_i})",r["peak_gap"]),
      (f"={argmax}",r["peak_hour"]),
      (f"={cntpos}",r["gap_slots"]),
      (f"=SUM(H{row_i}:W{row_i})",r["net_gap"]),
      (f"=E{row_i}*(1-F{row_i})*G{row_i}/{OV_SHEET}!$B$10",r["demand_rh"]),
      (f"=SUM({supply_terms})",r["supply_rh"]),
      (f"=IF(AC{row_i}=0,0,AB{row_i}/AC{row_i})",r["util"]),
      (f"=X{row_i}*{OV_SHEET}!$B$10/G{row_i}",r["peak_eq"]),
    ]
    gp_rows.append(row)
ws=sheet_table(wb,"运力缺口测算",f"{ENTITY} · 骑手运力需求与缺口测算（84行×16小时档）",
 ["分区ID","预测日期","星期ISO","城市","预测日订单量(单)","历史取消率","单均件数"]+
 [f"{h}:00缺口(骑手)" for h in HOURS]+
 ["峰值缺口骑手数","缺口峰值小时","缺口时段数","日净缺口骑手时","当日需求骑手时","当日供给骑手时","日均运力利用率","峰值缺口订单当量(单/时)"],
 gp_rows,[12,14,10,10,14,12,10]+[9]*16+[10,8,10,12,12,12,12,12],
 {**{8+i:NUM2 for i in range(16)},**gp_fmts},
 ["小时缺口=小时订单量×(1-取消率)×单均件数÷12-在岗骑手数；峰值缺口=当日缺口最大值；"
  "缺口时段数=缺口>0的小数目数；利用率=需求骑手时÷供给骑手时。"])

# 分区增援建议
zs_fmts={3:NUM1,4:NUM2,6:"yyyy-mm-dd",7:"#,##0",8:NUM1,9:"#,##0"}
zs_rows=[]
for zi,z in enumerate(ZSUM):
    r0 = 4 + zi*FC_DAYS   # 该分区在运力缺口测算的首行
    zr = 4 + zi           # 该分区在增援建议的行号
    p, pr = z["zone_peak"], z["peak_rec"]
    peak_date_exp = "—" if p <= 0 else float(to_excel(pr["date"]))
    peak_hour_exp = "—" if p <= 0 else pr["peak_hour"]
    peak_eq_exp = "—" if p <= 0 else p * RIDER_PIECE_CAP / z["items"]
    # 峰值缺口日期/小时：嵌套IF定位峰值日（X列=当日峰值缺口，B列=日期，Y列=峰值小时）
    terms_d, terms_h = [], []
    for k in range(FC_DAYS):
        rr = r0 + k
        terms_d.append(f"IF({GP_SHEET}!$X${rr}=$D{zr},{GP_SHEET}!$B${rr},")
        terms_h.append(f"IF({GP_SHEET}!$X${rr}=$D{zr},{GP_SHEET}!$Y${rr},")
    inner_d = "".join(terms_d) + f"{GP_SHEET}!$B${r0+FC_DAYS-1}" + ")"*FC_DAYS
    inner_h = "".join(terms_h) + f"{GP_SHEET}!$Y${r0+FC_DAYS-1}" + ")"*FC_DAYS
    fdate = f"=IF(D{zr}<=0,\"—\",{inner_d})"
    fhour = f"=IF(D{zr}<=0,\"—\",{inner_h})"
    zs_rows.append([
      (f"={ZD_SHEET}!A{r0}",z["zone"]),
      (f"=VLOOKUP($A{zr},{ZONE_SNAP},2,FALSE)",z["city"]),
      (f"=SUMIF({ZD_SHEET}!$A$4:$A$87,$A{zr},{ZD_SHEET}!$H$4:$H$87)",z["total_orders"]),
      (f"=MAX({GP_SHEET}!$X${r0}:$X${r0+FC_DAYS-1})",p),
      (f"=IF(D{zr}>={OV_SHEET}!$B$12,\"严重缺口\",IF(D{zr}>={OV_SHEET}!$B$11,\"中度缺口\",IF(D{zr}>0,\"轻度缺口\",\"无缺口\")))",z["grade"]),
      (fdate,peak_date_exp),(fhour,peak_hour_exp),
      (f"=IF(D{zr}<=0,\"—\",D{zr}*{OV_SHEET}!$B$10/VLOOKUP($A{zr},{ZONE_SNAP},10,FALSE))",peak_eq_exp),
      (f"=IF(D{zr}<=0,0,MAX(1,ROUND(D{zr},0)))",z["suggest_riders"]),
      z["donor_text"],z["suggestion"],f"{z['owner']} / {z['deadline']}"])
sheet_table(wb,"分区增援建议",f"{ENTITY} · 分区运力缺口与增援建议（12分区）",
 ["分区ID","城市","7天预测订单量(单)","峰值缺口骑手数","缺口等级","峰值缺口日期","峰值缺口小时",
  "峰值缺口订单当量(单/时)","建议增援骑手数","增援来源","增援建议","责任与时限"],
 zs_rows,[12,10,16,14,10,14,12,18,12,22,72,30],zs_fmts,
 ["峰值缺口骑手数=未来7天各预测日峰值缺口最大值；缺口等级按总览参数判定；"
  "建议增援骑手数=MAX(1,ROUND(峰值缺口,0))，仅缺口分区给出。"])

# 预测说明（公式底稿快照）
ws=wb.create_sheet("预测说明")
ws.cell(1,1,f"{ENTITY} · 预测计算底稿快照").font=TF; ws.merge_cells("A1:Q1")
ws.cell(3,1,"本表为复算公式唯一数据源：活动日历（行17-23，7天）、分区主数据（行27-38，12分区）、"
              "历史日订单快照（行42-713，672行）、小时占比矩阵（行717-800，84行）、"
              "品类占比矩阵（行804-887，84行）、骑手供给矩阵（行891-974，84行）。口径见附件01。").font=NF
ws.merge_cells("A3:Q3"); ws.row_dimensions[3].height=30
labels=[(15,"一、活动与天气日历（预测窗口7天）"),(25,"二、分区主数据（12分区）"),
        (40,"三、历史日订单快照（672行=12分区×7星期几×8周）"),(715,"四、小时订单占比矩阵（84行=12分区×7星期几）"),
        (802,"五、品类结构占比矩阵（84行=12分区×7星期几）"),(889,"六、骑手供给矩阵（84行=12分区×7星期几）")]
for rr,txt in labels:
    ws.cell(rr,1,txt).font=HF; ws.merge_cells(start_row=rr,start_column=1,end_row=rr,end_column=8)
# 一、日历
for j,h in enumerate(["预测日期","星期ISO","星期","活动名称","活动系数","天气","天气系数"],1):
    put(ws,16,j,h,bold=True,fill=HDR)
for i,d in enumerate(FORECAST_DATES):
    iso,wname,an,act,weather,wfac = CAL[d]
    row=[d,iso,wname,an,act,weather,wfac]
    fmts={1:"yyyy-mm-dd",5:"0.00",7:"0.00"}
    for j,v in enumerate(row,1): put(ws,17+i,j,v,fmt=fmts.get(j))
# 二、分区主数据
for j,h in enumerate(["分区ID","城市","分区名","所属区县","门店数","社区人口密度(万人/km²)","营业开始(时)","营业结束(时)","历史取消率","单均件数"],1):
    put(ws,26,j,h,bold=True,fill=HDR)
for i,z in enumerate(ZONES):
    row=[z[0],z[1],z[2],z[3],z[4],z[5],z[6],z[7],z[8],z[9]]
    fmts={5:"#,##0",6:"0.0",7:"#,##0",8:"#,##0",9:"0.00%",10:"0.0"}
    for j,v in enumerate(row,1): put(ws,27+i,j,v,fmt=fmts.get(j))
# 三、历史日订单
for j,h in enumerate(["分区ID","星期ISO","星期","周次","日订单量"],1):
    put(ws,41,j,h,bold=True,fill=HDR)
for i,row in enumerate(hist_rows):
    fmts={2:"#,##0",3:"#,##0",4:"#,##0",5:"#,##0"}
    for j,v in enumerate(row,1): put(ws,42+i,j,v,fmt=fmts.get(j))
# 四、小时占比
for j,h in enumerate(["键(分区|星期几)"]+[f"{h}:00" for h in HOURS],1):
    put(ws,716,j,h,bold=True,fill=HDR)
for i,(key,vals) in enumerate([(f"{z[0]}|{w}",SHARE[(z[0],w)]) for z in ZONES for w in range(1,8)]):
    put(ws,717+i,1,key)
    for j,v in enumerate(vals,2): put(ws,717+i,j,v,fmt="0.000000")
# 五、品类占比
for j,h in enumerate(["键(分区|星期几)"]+CATS,1):
    put(ws,803,j,h,bold=True,fill=HDR)
for i,(key,vals) in enumerate([(f"{z[0]}|{w}",MIX[(z[0],w)]) for z in ZONES for w in range(1,8)]):
    put(ws,804+i,1,key)
    for j,v in enumerate(vals,2): put(ws,804+i,j,v,fmt="0.000000")
# 六、骑手供给
for j,h in enumerate(["键(分区|星期几)"]+[f"{h}:00" for h in HOURS],1):
    put(ws,890,j,h,bold=True,fill=HDR)
for i,(key,vals) in enumerate([(f"{z[0]}|{w}",SUPPLY[(z[0],w)]) for z in ZONES for w in range(1,8)]):
    put(ws,891+i,1,key)
    for j,v in enumerate(vals,2): put(ws,891+i,j,v,fmt="#,##0")
autowidth(ws,[16,10,10,16,12,10,12]+[8]*10); wrap_all(ws,1); ws.freeze_panes="A16"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
zone_order_totals=[z["total_orders"] for z in ZSUM]
stats_rows=[
 ("分区日预测行数",("=COUNTA('分区日预测'!$A$4:$A$87)",84),"12分区×7天"),
 ("小时级预测行数",("=COUNTA('小时级订单预测'!$A$4:$A$87)",84),"与分区日预测对齐"),
 ("小时档数",("=COUNTA('小时级订单预测'!$F$2:$U$2)",16),"08:00-23:00"),
 ("历史日订单快照行数",("=COUNTA('预测说明'!$A$42:$A$713)",N_HIST),"12×7×8"),
 ("小时占比快照行数",("=COUNTA('预测说明'!$A$717:$A$800)",84),"12×7"),
 ("品类占比快照行数",("=COUNTA('预测说明'!$A$804:$A$887)",84),"12×7"),
 ("骑手供给快照行数",("=COUNTA('预测说明'!$A$891:$A$974)",84),"12×7"),
 ("活动日历行数",("=COUNTA('预测说明'!$A$17:$A$23)",7),"预测窗口7天"),
 ("分区主数据行数",("=COUNTA('预测说明'!$A$27:$A$38)",12),"3城12分区"),
 ("日级品类勾稽差合计",("=SUM('分区日预测'!$N$4:$N$87)",0.0),"品类合计=预测日订单量"),
 ("小时级勾稽差合计",("=SUM('小时级订单预测'!$V$4:$V$87)",0.0),"小时合计=预测日订单量"),
 ("缺口等级分布合计",(f"=COUNTIF({ZS_SHEET}!$E$4:$E$15,\"严重缺口\")+COUNTIF({ZS_SHEET}!$E$4:$E$15,\"中度缺口\")+COUNTIF({ZS_SHEET}!$E$4:$E$15,\"轻度缺口\")+COUNTIF({ZS_SHEET}!$E$4:$E$15,\"无缺口\")",12),"四档互斥"),
 ("订单总量勾稽",(f"=ROUND(SUM('小时级订单预测'!$E$4:$E$87)-{OV_SHEET}!$B$21,2)",0.0),"小时级合计=日级合计"),
 ("分区订单合计勾稽",(f"=ROUND(SUM({ZS_SHEET}!$C$4:$C$15)-{OV_SHEET}!$B$21,2)",0.0),"分区合计=全网合计"),
 ("12分区7日订单量样本标准差",("=_xlfn.STDEV.S('分区增援建议'!$C$4:$C$15)",ZONE_TOT_SD),"分区量级差异"),
 ("增援骑手合计勾稽",(f"=ROUND(SUM({ZS_SHEET}!$I$4:$I$15)-{OV_SHEET}!$B$32,2)",0.0),"两处合计一致"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：分区日预测=小时合计=品类合计；分区合计=全网合计；所有勾稽差必须为0。",
 "同星期几基准=该分区同星期几近8周日订单量均值；预测日订单量=基准×活动系数×天气系数。",
 "小时订单量=预测日订单量×同星期几小时占比；品类日订单量=预测日订单量×同星期几品类占比。",
 "小时运力缺口=小时订单量×(1-取消率)×单均件数÷12-在岗骑手数；缺口等级按峰值缺口骑手数分档。",
 "本报告基准窗口2026-12-04至2026-12-10，覆盖一个周末；供排班预测与增援调度使用。"]
for k,n in enumerate(notes,22):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[26,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
n_formulas=len(EXPECT)
out=os.path.join(DEL,"区域即时订单量预测与运力缺口报告.xlsx")
save_cached(wb,out)
print("saved",out,"formulas=",n_formulas)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,
 "forecast_start":FORECAST_START.isoformat(),"forecast_end":FORECAST_DATES[-1].isoformat(),
 "zones":len(ZONES),"forecast_days":FC_DAYS,"hours":len(HOURS),"cats":len(CATS),
 "hist_rows":N_HIST,"zone_day_rows":len(ZD),"matrix_rows":84,
 "grand_orders":GRAND_ORDERS,"grand_pieces":GRAND_PIECES,
 "peak_date":PEAK_DATE.isoformat(),"peak_date_orders":day_tot[PEAK_DATE],
 "weekday_orders":{WD_NAME[k]:CNT_WD[k] for k in sorted(CNT_WD)},
 "cat_totals":CAT_TOT,"cat_shares":CAT_SHARE,
 "grades":{k:CNT_GRADE[k] for k in ["严重缺口","中度缺口","轻度缺口","无缺口"]},
 "gap_slots_total":sum(r["gap_slots"] for r in ZD),
 "net_gap_rh_total":sum(r["net_gap"] for r in ZD),
 "demand_rh_total":TOTAL_DEMAND_RH,"supply_rh_total":TOTAL_SUPPLY_RH,
 "util_overall":TOTAL_DEMAND_RH/TOTAL_SUPPLY_RH,
 "suggest_riders_total":TOTAL_SUGGEST,
 "zone_totals_sd":ZONE_TOT_SD,
 "per_zone":[{"id":z["zone"],"city":z["city"],"name":z["name"],"orders":z["total_orders"],
   "pieces":z["total_pieces"],"peak_gap":z["zone_peak"],"peak_date":z["peak_rec"]["date"].isoformat(),
   "peak_hour":z["peak_rec"]["peak_hour"],"grade":z["grade"],"donors":z["donors"],
   "suggest_riders":z["suggest_riders"],"gap_slots":z["gap_slots"],
   "net_gap_rh":z["net_gap"],"suggestion":z["suggestion"],"owner":z["owner"],"deadline":z["deadline"]}
   for z in ZSUM],
 "thresholds":{"gap_mid":GAP_MID,"gap_severe":GAP_SEVERE,"rider_piece_cap":RIDER_PIECE_CAP},
 "attachments":["附件01_预测任务书与口径规则.xlsx","附件02_分区与门店台账.xlsx",
   "附件03_历史订单与小时分布.xlsx","附件04_活动与天气日历.xlsx","附件05_骑手排班与运力台账.xlsx"],
 "deliverable":"区域即时订单量预测与运力缺口报告.xlsx",
 "sheets":["预测结论总览","分区日预测","小时级订单预测","运力缺口测算","分区增援建议","预测说明","统计与核验"],
 "formula_count":n_formulas,"cache_count":n_formulas,
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json（供 build_form_assets.py 消费；数字全部来自上方实算变量） ----------
ZB = {z["zone"]: z for z in ZSUM}
f2 = lambda x: f"{x:,.2f}"
GAP_TOT = sum(r["gap_slots"] for r in ZD)
WSHARE = WEEKEND_ORDERS / GRAND_ORDERS
UTIL_PCT = TOTAL_DEMAND_RH / TOTAL_SUPPLY_RH * 100
CAT_PCT = [c * 100 for c in CAT_SHARE]

golden = f"""《区域即时订单量预测与运力缺口报告》
（棉朵BloomBaby · 上海/杭州/南京3城12个即时配送分区 · 预测窗口2026-12-04至2026-12-10 · 常规周末与日常活动口径）

一、总体结论
未来7天（2026-12-04至2026-12-10，覆盖一个周末）12个即时配送分区5类商品小时级订单量预测合计{f2(GRAND_ORDERS)}单、{f2(GRAND_PIECES)}件；峰值预测日为2026-12-05（周六），当日全网订单量{f2(day_tot[PEAK_DATE])}单，周六+周日两日订单占比{WSHARE*100:.2f}%。按分区级峰值缺口骑手数判定缺口等级：严重缺口{CNT_GRADE['严重缺口']}个分区（SH-01五角场店群、SH-03静安寺店群）、中度缺口{CNT_GRADE['中度缺口']}个分区、轻度缺口{CNT_GRADE['轻度缺口']}个分区（HZ-04未来科技城店群）、无缺口{CNT_GRADE['无缺口']}个分区（NJ-04仙林店群）；缺口时段合计{GAP_TOT}个小时档，日净缺口骑手时合计{f2(sum(r['net_gap'] for r in ZD))}，建议增援骑手合计{TOTAL_SUGGEST}名。全网日均运力利用率{UTIL_PCT:.2f}%（需求骑手时{f2(TOTAL_DEMAND_RH)}÷供给骑手时{f2(TOTAL_SUPPLY_RH)}）。

二、预测口径与窗口
预测窗口2026-12-04（周五）至2026-12-10（周四）共7天、覆盖一个周末；小时档08:00-23:00共16个整点档；同星期几基准=该分区同星期几近8周日订单量均值；预测日订单量=同星期几基准×活动系数×天气系数（系数逐日来自附件04）；小时订单量=预测日订单量×同星期几小时占比；品类日订单量=预测日订单量×同星期几品类占比。本预测为常规周末与日常活动口径，不做大促异常日剔除与置信区间；双12大促峰值专项不在本任务范围。

三、分区日订单量与品类结构
分区日预测84行=12分区×7天。全网品类合计：纸尿裤{f2(CAT_TOT[1])}单（{CAT_PCT[1]:.2f}%）、奶粉应急装{f2(CAT_TOT[0])}单（{CAT_PCT[0]:.2f}%）、婴幼儿洗护{f2(CAT_TOT[3])}单（{CAT_PCT[3]:.2f}%）、辅食{f2(CAT_TOT[4])}单（{CAT_PCT[4]:.2f}%）、湿巾{f2(CAT_TOT[2])}单（{CAT_PCT[2]:.2f}%）。分区7天订单量最高为SH-01五角场店群{f2(max(zone_totals))}单、最低为HZ-04未来科技城店群{f2(min(zone_totals))}单，分区间样本标准差{ZONE_TOT_SD:.2f}单。星期结构：周六{f2(CNT_WD[6])}单、周日{f2(CNT_WD[7])}单为两个峰值日，周一{f2(CNT_WD[1])}单为低谷。

四、骑手运力需求与缺口识别
小时需求骑手数=小时订单量×(1-历史取消率)×单均件数÷12（骑手小时件量产能12件/骑手·小时）；在岗供给按分区×星期几×小时档既定排班。分区级峰值缺口：严重缺口SH-01五角场店群{ZB['SH-01']['zone_peak']:.3f}名（2026-12-05 19:00档）、SH-03静安寺店群{ZB['SH-03']['zone_peak']:.3f}名（2026-12-05 19:00档）；中度缺口8分区峰值{min(z['zone_peak'] for z in ZSUM if z['grade']=='中度缺口'):.3f}-{max(z['zone_peak'] for z in ZSUM if z['grade']=='中度缺口'):.3f}名；轻度缺口HZ-04未来科技城店群{ZB['HZ-04']['zone_peak']:.3f}名（2026-12-06 12:00档）；无缺口NJ-04仙林店群{ZB['NJ-04']['zone_peak']:.3f}名。缺口时段合计{GAP_TOT}个小时档，峰值集中于周六/周日晚高峰。

五、分区增援建议
建议增援骑手合计{TOTAL_SUGGEST}名：严重缺口SH-01调{ZB['SH-01']['suggest_riders']}名、SH-03调{ZB['SH-03']['suggest_riders']}名（上海市内无同城富余分区，启用平台跨区机动池，峰值日前1天17:00前完成调拨）；中度缺口SH-02调{ZB['SH-02']['suggest_riders']}名、SH-04调{ZB['SH-04']['suggest_riders']}名（启用平台跨区机动池）、HZ-01调{ZB['HZ-01']['suggest_riders']}名与HZ-03调{ZB['HZ-03']['suggest_riders']}名（来源HZ-04同时段富余）、HZ-02调{ZB['HZ-02']['suggest_riders']}名（平台跨区机动池）、NJ-01调{ZB['NJ-01']['suggest_riders']}名、NJ-02调{ZB['NJ-02']['suggest_riders']}名、NJ-03调{ZB['NJ-03']['suggest_riders']}名（来源NJ-04同时段富余）；轻度缺口HZ-04调{ZB['HZ-04']['suggest_riders']}名机动值守；无缺口NJ-04维持现排班。缺口等级互斥分布：严重{CNT_GRADE['严重缺口']}/中度{CNT_GRADE['中度缺口']}/轻度{CNT_GRADE['轻度缺口']}/无缺口{CNT_GRADE['无缺口']}=12分区。

六、统计核验
分区日预测=小时合计=品类合计勾稽差=0；分区合计=全网合计{f2(GRAND_ORDERS)}单；672行历史快照、84行小时/品类占比矩阵、84行骑手供给矩阵、7行活动日历、12分区主数据闭合；缺口等级合计=12分区；全网日均运力利用率{UTIL_PCT:.2f}%。"""

PROMPT = f"""你是棉朵BloomBaby即时配送调度运营专员。棉朵BloomBaby在上海/杭州/南京3城运营12个即时配送分区，覆盖奶粉应急装、纸尿裤、湿巾、婴幼儿洗护、辅食5类高频母婴商品。需对未来7天（以附件04活动与天气日历为准）各分区5类商品的小时级订单量开展常规周末预测，并测算骑手运力需求、识别运力缺口、输出分区增援建议，形成《区域即时订单量预测与运力缺口报告.xlsx》，供排班排产、跨区增援与运力缺口处置使用。

现提供：附件01预测任务书与口径规则（预测窗口、同星期几基准、活动/天气系数、小时与品类拆分、骑手需求折算、缺口分档与增援规则、统计闭合口径）；附件02分区与门店台账（12个分区的城市、门店数、社区人口密度、营业时段、历史取消率与单均件数）；附件03历史订单与小时分布（近8周同星期几日订单量672行、小时订单占比矩阵84行、品类结构占比矩阵84行）；附件04活动与天气日历（预测窗口7天逐日活动系数与天气系数）；附件05骑手排班与运力台账（分区×星期几×小时档在岗骑手数84行、骑手小时件量产能12件/骑手·小时）。

请完成：①建立预测口径——预测日订单量=该分区同星期几近8周日订单量均值×活动系数×天气系数；②测算区域订单量——按12分区×7天=84行输出预测日订单量，并拆分到16个小时档与5个品类；③测算骑手运力需求——小时需求骑手数=小时订单量×(1-历史取消率)×单均件数÷12，当日需求骑手时与在岗供给骑手时核算日均运力利用率；④识别运力缺口——小时运力缺口=需求骑手数-在岗骑手数，按分区级峰值缺口骑手数分档（>0且<1.00轻度、≥1.00且<3.00中度、≥3.00严重、≤0无缺口），统计缺口时段数与日净缺口；⑤输出分区增援建议——给出峰值缺口日期/小时、峰值缺口订单当量、建议增援骑手数=MAX(1,ROUND(峰值缺口,0))、增援来源（同城同时段富余分区或平台跨区机动池）、责任岗位与时限；⑥完成统计闭合——84行分区日预测、672行历史快照、缺口等级12分区合计、品类/小时/分区合计勾稽差均=0。

注意：本预测为常规周末与日常活动口径，预测窗口覆盖一个周末；大促异常日剔除、大促系数、双口径缺口与置信区间等双12峰值专项内容不在本任务范围。"""

STEPS = [
 "锁定预测窗口与口径：以附件04活动日历为预测窗口（2026-12-04至2026-12-10共7天、覆盖一个周末），小时档08:00-23:00共16档、5类商品；同星期几基准=该分区同星期几近8周日订单量均值，周次1=预测日前最近一个同星期几。",
 "测算分区日订单量：按12分区×7天=84行计算预测日订单量=同星期几基准×活动系数×天气系数，按同星期几品类占比拆5类、按单均件数折算预测件数，完成品类合计=预测日订单量勾稽。",
 "拆分小时级订单量：84行×16小时档=预测日订单量×同星期几小时占比，校验每行小时合计=预测日订单量、日合计勾稽差=0。",
 "测算骑手运力需求与缺口：小时需求骑手数=小时订单量×(1-历史取消率)×单均件数÷12（产能12件/骑手·小时），与分区×星期几×小时档在岗供给逐小时相减得缺口，统计峰值缺口、缺口时段数、日净缺口与日均运力利用率。",
 "判定缺口等级并输出增援建议：按分区级峰值缺口骑手数分四档（>0且<1.00轻度、≥1.00且<3.00中度、≥3.00严重、≤0无缺口），给出峰值缺口日期/小时/订单当量、建议增援骑手数=MAX(1,ROUND(峰值缺口,0))、同城富余来源（同时段margin>0前2名）或平台跨区机动池、责任岗位与时限。",
 f"闭合统计与核验：复核84行分区日预测、672行历史快照、84行占比/供给矩阵、7行日历、12分区主数据；分区合计=全网合计{f2(GRAND_ORDERS)}单、{f2(GRAND_PIECES)}件，缺口等级分布严重{CNT_GRADE['严重缺口']}/中度{CNT_GRADE['中度缺口']}/轻度{CNT_GRADE['轻度缺口']}/无缺口{CNT_GRADE['无缺口']}，各项勾稽差=0。",
]

R = lambda *a: list(a)
spec_rubrics = [
 R("预测窗口与同星期几基准口径建立完整正确",
   "预测窗口=2026-12-04至2026-12-10共7天、覆盖一个周末；同星期几基准=该分区同星期几近8周日订单量均值；预测日订单量=基准×活动系数×天气系数；分区日预测84行=12分区×7天",
   "常规周末预测须按星期几对齐历史同口径样本，统一自然月或全部历史平均会丢失周末效应；活动系数与天气系数为逐日乘性独立调整，不互斥",
   "附件01口径规则、附件03历史快照、附件04日历；交付物预测结论总览参数区/分区日预测基线列/预测说明日历块",
   "窗口7天、基准8周、84行计数闭合，容差±0",
   "允许窗口表述为未来7天（12-04至12-10）等等价日期区间；基线可用均值或说明理由的稳健估计，但须8个同星期几样本",
   "用自然月或全部历史平均替代同星期几基准、或漏乘天气系数——预测窗口与口径建立失败"),
 R("分区日订单量预测核算正确",
   f"84行分区日预测全部正确：每行预测日订单量=同星期几8周均值×当日活动系数×天气系数；全网合计{f2(GRAND_ORDERS)}单、{f2(GRAND_PIECES)}件",
   "系数逐日取自附件04日历，基线逐分区逐星期几取自672行历史快照；底层全精度计算、显示保留1位小数",
   "附件03历史快照、附件04日历、交付物分区日预测E-H列与预测说明快照",
   "单行订单量容差±0.05单，全网合计容差±0.5单；预测件数=订单量×单均件数",
   "允许列顺序与表头措辞调整；单分区日量级约240-780单",
   "基线周次对齐错误或系数引用错列——分区日预测失真"),
 R("小时级订单量拆分正确且勾稽闭合",
   "84行×16小时档=1,344格小时订单量全部正确：小时订单量=预测日订单量×同星期几小时占比；每行16档合计=预测日订单量、日合计勾稽差=0",
   "小时占比按分区×星期几归一化合计=1；营业时段外占比为0、机动值守不产生订单量",
   "附件03小时占比矩阵、交付物小时级订单预测F-V列",
   "每格容差±0.05单；日合计勾稽差=0",
   "小时档标签可写08:00-23:00或8-23时等",
   "占比未归一化直接相乘、或跨星期几混用占比——小时拆分失败"),
 R("品类订单量拆分正确",
   f"日级5品类拆分正确：品类日订单量=预测日订单量×同星期几品类占比；5类合计=预测日订单量；全网品类合计纸尿裤{f2(CAT_TOT[1])}、奶粉应急装{f2(CAT_TOT[0])}、婴幼儿洗护{f2(CAT_TOT[3])}、辅食{f2(CAT_TOT[4])}、湿巾{f2(CAT_TOT[2])}单",
   "品类占比全日一致不按小时再拆，5类互斥归集且占比合计=1",
   "附件03品类占比矩阵、交付物分区日预测I-M列",
   "品类合计容差±0.05单/行；占比合计=1",
   "品类列顺序可调整",
   "品类占比行列转置或与小时占比混淆——品类拆分失败"),
 R("骑手运力需求测算正确",
   f"小时需求骑手数=小时订单量×(1-历史取消率)×单均件数÷12；全网需求骑手时{f2(TOTAL_DEMAND_RH)}、供给骑手时{f2(TOTAL_SUPPLY_RH)}、日均运力利用率{UTIL_PCT:.2f}%",
   "12为骑手小时件量产能（件/骑手·小时）；取消率按分区给定，供给按星期几×小时档既定排班不随预测调整",
   "附件02台账、附件05供给矩阵与产能参数、交付物运力缺口测算AB-AD列/预测结论总览参数区",
   "需求骑手时容差±0.5，利用率容差±0.1%",
   "产能参数可在预测结论总览参数区集中给出",
   "漏乘(1-取消率)或件数/订单量口径混用——运力需求测算失真"),
 R("运力缺口识别与四档分级正确",
   f"逐小时缺口、峰值缺口、缺口时段数与四档等级判定正确：分区级峰值缺口=7天各日峰值最大值；分档>0且<1.00轻度、≥1.00且<3.00中度、≥3.00严重、≤0无缺口；分布严重{CNT_GRADE['严重缺口']}/中度{CNT_GRADE['中度缺口']}/轻度{CNT_GRADE['轻度缺口']}/无缺口{CNT_GRADE['无缺口']}；缺口时段合计{GAP_TOT}",
   "营业时段外1-3名机动值守形成结构性富余，缺口集中在晚高峰；四档互斥按分区级峰值缺口判定",
   "附件05供给矩阵、交付物运力缺口测算H-AD列/分区增援建议",
   "峰值缺口容差±0.01名；等级分布必须2/8/1/1；缺口时段数容差±2",
   "缺口时段边界小时口径可±1",
   "供给与需求口径错位（如按日均供给对比）或分档界用错——缺口识别失败"),
 R("分区增援建议完整可执行",
   f"12分区增援建议完整：建议增援骑手数=MAX(1,ROUND(峰值缺口,0))仅缺口分区给出；合计{TOTAL_SUGGEST}名；严重缺口SH-01调{ZB['SH-01']['suggest_riders']}名/SH-03调{ZB['SH-03']['suggest_riders']}名启用平台跨区机动池；中度缺口按同城富余来源或平台池；无缺口NJ-04维持排班",
   "增援须落到峰值缺口日期/小时与责任岗位时限才可执行；同城富余按同时段margin>0筛选前2名，无同城富余时启用平台跨区机动池",
   "交付物分区增援建议、运力缺口测算峰值列",
   "建议人数容差±1名/分区；合计{TOTAL_SUGGEST}名",
   "增援来源可写分区ID或平台跨区机动池等表述",
   "全分区一刀切建议或无缺口分区也给增援——增援建议不可执行"),
 R("统计闭合与勾稽核验完整",
   "计数闭合与勾稽差全部=0：84行分区日预测、672行历史快照、84行占比/供给矩阵、7行日历、12分区主数据；日级品类合计=预测日订单量、小时合计=预测日订单量、分区合计=全网合计39,768.41单；缺口等级合计=12",
   "可审计交付物要求每个汇总数可回溯到行级公式，勾稽差必须为0",
   "交付物统计与核验表、各计算表勾稽列",
   "勾稽差=0；行数容差±0",
   "核验表形式与列序可不同",
   "缺勾稽列或合计与明细不符——审计链断裂"),
 R("交付物结构与可审计性达标",
   "单一xlsx交付物含结论总览+明细计算+底稿快照+核验共7张工作表；关键结果由公式引用明细与底稿快照计算而非硬编码",
   "数字必须能从输入附件复算，静态结论或无公式明细不满足可审计要求；预测说明快照是公式唯一数据源",
   "deliverables/区域即时订单量预测与运力缺口报告.xlsx",
   "结构完整；关键汇总数与golden一致",
   "工作表命名与列顺序可调整",
   "只给结论无过程、或结果与附件数据无法勾稽——交付不可用"),
 R("周末结构与运力洞察（加分项）",
   f"指出缺口集中在周六/周日12:00-20:00晚高峰档、上海分区无同城富余需平台溢出、全周日净缺口为负({f2(sum(r['net_gap'] for r in ZD))}骑手·小时)但峰值结构性紧张等至少2条有数据支撑的洞察",
   "运力缺口是时段结构问题而非总量不足，增援应对齐峰值窗口而非全天铺开",
   "交付物预测结论总览/分区增援建议/运力缺口测算",
   "洞察须有数据支撑",
   "洞察表述不限",
   "只复述数字无业务解读——增值不足"),
]

spec = {
 "tid": TID,
 "s2": "即时配送调度监控工作流",
 "s3": "预测区域即时订单量",
 "industry": "零售电商",
 "meta_hit": True,
 "skill_desc": "即时配送调度监控工作流是「履约与配送」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"大促订单高峰或时段运力预警触发\"启动，编排原子Skill并交付\"形成可审计的区域订单量预测与运力测算结果\"。",
 "roles": "调度运营专员、配送运营经理、履约计划专员、同城配送主管、运力规划分析师、即时零售运营",
 "ability_options": "预测区域即时订单量 ||| 按同星期几基准与活动系数测算 ||| 骑手运力需求测算 ||| 运力缺口识别 ||| 输出增援建议",
 "ability_pick": [0, 1, 2, 3, 4],
 "qualification": "8年即时配送与同城履约运营经验，主导过连锁母婴即时零售3城12分区的订单量预测与运力测算闭环；熟悉同星期几基准对齐、活动/天气系数合成、小时级订单拆分、骑手小时件量产能折算、运力缺口分档与分区增援调度；能够把分区台账、历史订单快照、占比矩阵、活动日历与骑手排班转化为可审计、可复算的区域订单量预测与运力缺口报告。",
 "prompt": PROMPT,
 "attach_list": "附件01_预测任务书与口径规则.xlsx；附件02_分区与门店台账.xlsx；附件03_历史订单与小时分布.xlsx；附件04_活动与天气日历.xlsx；附件05_骑手排班与运力台账.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为区域即时订单量预测与运力缺口测算不是单表求和。附件01固化预测窗口、同星期几基准、系数口径、小时/品类拆分、运力折算、缺口分档与增援规则及统计闭合口径；附件02提供12个分区的城市归属、门店数、人口密度、营业时段、历史取消率与单均件数主数据；附件03提供672行同星期几历史日订单快照与84行小时占比、84行品类占比矩阵，是基线与拆分的唯一输入；附件04提供预测窗口7天逐日活动系数与天气系数；附件05提供84行分区×星期几×小时档骑手供给矩阵与12件/骑手·小时产能参数。缺任一附件，基线、系数、拆分、需求或缺口均不能唯一复算。",
 "long_attach2": "交付物含7张工作表：预测结论总览给出窗口/天数/分区/小时档/基准周数/产能与分档界参数及订单总量、缺口分布、增援合计、利用率、品类占比等汇总数字；分区日预测保留12分区×7天=84行基线、系数、日预测、5品类拆分与件数；小时级订单预测保留84行×16小时档拆分与日合计勾稽；运力缺口测算保留84行×16小时档缺口、峰值缺口/时段数/净缺口、需求供给骑手时、利用率与峰值缺口订单当量；分区增援建议输出12分区峰值缺口日期/小时/当量、缺口等级、建议增援骑手数、增援来源、建议与责任时限；预测说明保存日历/分区主数据/历史快照/占比矩阵/供给矩阵五类底稿供公式唯一引用；统计与核验说明闭合84行复算、672行快照与勾稽。该底稿是排班预测与跨区调度的执行依据，压缩会丢失证据链。",
 "steps": STEPS,
 "golden": golden,
 "deliverable": "区域即时订单量预测与运力缺口报告.xlsx（deliverables/，7个工作表：预测结论总览/分区日预测/小时级订单预测/运力缺口测算/分区增援建议/预测说明/统计与核验，真实公式含OOXML缓存）",
 "rubrics": spec_rubrics,
 "online": False,
 "difficulty": "high",
 "position": "调度运营专员",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written")
