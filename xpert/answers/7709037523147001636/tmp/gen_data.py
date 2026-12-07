#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037523147001636 供应商交付指标核算（棉朵BloomBaby 12家核心供应商×186张2026Q4 PO）。"""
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

TID = "7709037523147001636"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
Q4_START, Q4_END = date(2026, 10, 1), date(2026, 12, 31)   # PO归属窗口：要求到货日落在Q4
REPORT_DATE = date(2027, 1, 10)                            # 核算报告基准日
CATS = ["纸尿裤", "湿巾", "洗护", "辅食", "喂养器具"]
# 交付等级判定阈值（准时发货率-笔数 / 订单满足率-数量 / 迟到PO数 / 在途PO数）
OT_D, OT_C, OT_A = 0.80, 0.90, 0.97
FILL_D, FILL_C, FILL_A = 0.90, 0.95, 0.99
LATE_D, LATE_C, LATE_A = 4, 2, 1
TR_D, TR_C = 3, 2
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
def money(x): return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# ---------- 主数据：12家核心供应商 ----------
# id,名称,品类,PO数,准时目标概率,短装概率,验收扣减概率,延迟幅度上限,在途PO数,分批偏置
SUPPLIERS = [
 ("G01","绿源纸业（苏州）有限公司","纸尿裤",16,1.00,0.00,0.01,5,0,1.00),
 ("G02","恒洁卫生用品有限公司","纸尿裤",15,0.95,0.10,0.02,8,1,0.80),
 ("G03","舒护健康护理有限公司","纸尿裤",15,0.74,0.25,0.06,14,3,0.70),
 ("G04","洁柔湿巾科技有限公司","湿巾",16,0.96,0.05,0.02,6,0,0.85),
 ("G05","纯棉世家湿巾有限公司","湿巾",15,0.86,0.15,0.03,10,2,0.75),
 ("G06","康贝洗护用品有限公司","洗护",16,0.97,0.03,0.02,5,0,0.85),
 ("G07","婴贝日化用品有限公司","洗护",15,1.00,0.00,0.00,4,0,1.00),
 ("G08","滋润婴童护理有限公司","洗护",16,0.76,0.28,0.07,15,3,0.70),
 ("G09","稚乐辅食科技有限公司","辅食",16,0.95,0.08,0.015,7,1,0.80),
 ("G10","美羚有机辅食有限公司","辅食",15,0.87,0.22,0.03,9,2,0.75),
 ("G11","乐孕喂养器具有限公司","喂养器具",15,0.94,0.06,0.01,8,1,0.80),
 ("G12","安宝奶瓶制品有限公司","喂养器具",16,0.84,0.18,0.03,11,2,0.75),
]
CONTACTS = ["王建国","李秀兰","张伟民","陈晓芸","刘志强","赵丽华","孙国强","周美玲","吴海涛","郑文静","冯建平","褚丽娟"]
CATS_CODE = {"纸尿裤":"NP","湿巾":"SJ","洗护":"XH","辅食":"FS","喂养器具":"YN"}
CAT_QTY = {"纸尿裤":(10000,30000,500),"湿巾":(20000,50000,1000),"洗护":(5000,15000,500),
           "辅食":(2000,9000,200),"喂养器具":(1000,4000,100)}
CAT_LEAD = {"纸尿裤":(16,22),"湿巾":(12,16),"洗护":(12,16),"辅食":(18,24),"喂养器具":(9,13)}
EXCLUDE_REASONS = ["客户改单需求变更","不可抗力-台风管制","质量召回重发","港口物流延误不可抗力","供应商产能不可抗力"]
# 计划：供应商id -> (剔除PO序号列表, 取消PO序号列表, 在途PO序号列表)
PLAN_EXCL = {"G01":[3],"G02":[7],"G03":[5],"G04":[9],"G05":[4],"G08":[6],"G10":[8],"G12":[10]}
PLAN_CANCEL = {"G02":[10],"G03":[11],"G05":[12],"G08":[12],"G12":[13]}
PLAN_PARTCANCEL = {"G04":[5],"G06":[9],"G09":[7],"G11":[3]}   # 部分取消：取消<订购，仍进入考核
PLAN_LATE = {"G02":[1],"G03":[0,1,2,4],"G04":[0],"G05":[2,8],"G06":[4],
             "G08":[0,1,2,5],"G09":[0],"G10":[2,5],"G11":[1],"G12":[1,4]}
             # 迟到PO序号：优先落在分批PO上以形成分批交付影响；G01/G07无迟到
# 在途PO取各供应商序号最大者（Q4末在途更真实）；数量=SUPPLIERS.transit_n

def grade_of(ot, fill, late, transit):
    if ot < OT_D or fill < FILL_D or late >= LATE_D or transit >= TR_D: return "D"
    if ot < OT_C or fill < FILL_C or late >= LATE_C or transit >= TR_C: return "C"
    if ot >= OT_A and fill >= FILL_A and late <= LATE_A and transit == 0: return "A"
    return "B"

# ---------- PO 明细生成（全实算，无随机） ----------
POS = []
gi = 0
for si, (sid, name, cat, n_po, ot_pct, short_p, reject_p, delay_span, transit_n, split_bias) in enumerate(SUPPLIERS):
    cat_idx = CATS.index(cat)
    for pi in range(n_po):
        po_seq = gi + 1
        po_id = f"PO2026Q4-{po_seq:04d}"
        lo_q, hi_q, step_q = CAT_QTY[cat]
        ordered = lo_q + ((gi * 37 + si * 11) % ((hi_q - lo_q) // step_q + 1)) * step_q
        lead_lo, lead_hi = CAT_LEAD[cat]
        lead = lead_lo + (gi * 5 + si) % (lead_hi - lead_lo + 1)
        ra = date(2026, 10, 3) + timedelta(days=(gi * 13 + si * 7) % 88)   # Q4内
        ps = ra - timedelta(days=lead)
        split = 1 if (gi * 7 + si * 3) % 10 < 3 else 0
        state = "考核"
        if pi in PLAN_CANCEL.get(sid, []): state = "取消"
        elif pi in PLAN_EXCL.get(sid, []): state = "剔除"
        elif pi >= n_po - transit_n: state = "在途"
        rec = dict(id=po_id, sid=sid, sname=name, cat=cat, cat_idx=cat_idx, mat="",
                   ordered=ordered, shipped=0, received=0, cancelled=0, in_transit=0,
                   ps=ps, aship=None, ra=ra, aarr=None, split=split, excl="", confirm="",
                   state=state, pi=pi, si=si, gi=gi)
        rec["mat"] = f"SKU-{CATS_CODE[cat]}-{si+1:02d}{(gi*5+si)%8+1:02d}"
        if state == "取消":
            rec.update(cancelled=ordered, confirm="已确认取消")
        elif state == "剔除":
            rec["excl"] = EXCLUDE_REASONS[(si + pi) % len(EXCLUDE_REASONS)]
            rec["confirm"] = "已确认" if (gi % 5) else "已确认延期"
            # 剔除PO按正常闭环生成（有实际到货）
            score = (gi * 37 + si * 17 + pi * 11) % 1000
            thr = ot_pct * 1000 * (split_bias if split else 1.0)
            on_time = score < thr
            sd = 0 if on_time else 1 + (gi * 7 + si * 3 + pi * 5) % delay_span
            td = 3 + (gi * 3 + si + cat_idx) % 6
            max_d = (REPORT_DATE - timedelta(days=td)) - ps
            sd = min(sd, max(0, max_d.days))
            rec["aship"], rec["aarr"] = ps + timedelta(days=sd), ps + timedelta(days=sd + td)
            rec.update(shipped=ordered, received=ordered)
        elif state == "在途":
            shipped_sub = (pi + si) % 10 < 7     # 70% 已发货在途 / 30% 未发货
            if shipped_sub:
                frac = 0.45 + 0.05 * ((gi * 3 + si) % 8)
                sh = int(ordered * frac / 10) * 10
                sh = max(10, min(ordered, sh))
                sd = min((gi * 5 + si) % 6, max(0, ((REPORT_DATE - ps).days - 1)))
                rec.update(shipped=sh, in_transit=sh, aship=ps + timedelta(days=sd),
                           confirm="已确认延期")
            else:
                rec.update(confirm="未确认")
        else:  # 考核
            on_time = pi not in PLAN_LATE.get(sid, ())
            sd = 0 if on_time else 1 + (gi * 7 + si * 3 + pi * 5) % delay_span
            td = 3 + (gi * 3 + si + cat_idx) % 6
            max_d = (REPORT_DATE - timedelta(days=td)) - ps
            sd = min(sd, max(0, max_d.days))
            aship = ps + timedelta(days=sd)
            aarr = aship + timedelta(days=td)
            if pi in PLAN_PARTCANCEL.get(sid, []):
                rec["cancelled"] = int(ordered * (0.10 + 0.05 * (gi % 4)) / 10) * 10
                rec["cancelled"] = max(10, min(ordered - 10, rec["cancelled"]))
            eff = ordered - rec["cancelled"]
            short = (gi * 11 + si * 7) % 100 < short_p * 100 and short_p > 0
            if short:
                frac = 0.05 + 0.03 * ((gi * 3 + si) % 4)      # 短装5%~14%
                sh = int(eff * (1 - frac) / 10) * 10
                sh = max(10, min(eff, sh))
            else:
                sh = eff
            rej = (gi * 13 + si * 5) % 100 < reject_p * 100 and reject_p > 0
            if rej:
                rfrac = 0.01 + 0.02 * ((gi * 7 + si) % 4)     # 验收扣减1%~7%
                rq = max(10, int(sh * rfrac / 10) * 10)
                rc = max(10, sh - rq)
            else:
                rc = sh
            rec.update(aship=aship, aarr=aarr, shipped=sh, received=rc)
            # 确认状态
            ship_late = sd > 0
            arr_late = (aarr - ra).days > 0
            if not ship_late and not arr_late:
                rec["confirm"] = "未确认" if gi % 23 == 0 else "已确认"
            elif ship_late:
                rec["confirm"] = "未确认" if gi % 4 == 0 else "已确认延期"
            else:
                rec["confirm"] = "已确认"
        POS.append(rec)
        gi += 1

assert len(POS) == 186, len(POS)
assert sum(s[3] for s in SUPPLIERS) == 186
# ---------- 口径分流与勾稽断言 ----------
for p in POS:
    p["eff"] = p["ordered"] - p["cancelled"]
    # 数量恒等式：有效订购 = 收货 + 在途 + 拒收 + 未交付余量
    p["reject"] = p["shipped"] - p["received"] - p["in_transit"]
    p["unfilled"] = p["eff"] - p["shipped"]
    assert p["reject"] >= 0 and p["unfilled"] >= 0 and p["received"] <= p["shipped"] <= p["eff"], p["id"]
    assert p["in_transit"] == p["shipped"] - p["received"] or p["state"] == "考核" or p["state"] == "取消" or p["state"] == "剔除", p["id"]
    if p["state"] == "取消":
        assert p["cancelled"] == p["ordered"] and p["shipped"] == p["received"] == p["in_transit"] == 0
        assert p["aship"] is None and p["aarr"] is None
    elif p["state"] == "剔除":
        assert p["excl"] and p["aarr"] is not None and p["aarr"] <= REPORT_DATE
        assert p["in_transit"] == 0
    elif p["state"] == "在途":
        assert p["aarr"] is None and p["received"] == 0
        if p["shipped"] > 0: assert p["in_transit"] == p["shipped"] and p["aship"] is not None
        else: assert p["in_transit"] == 0 and p["aship"] is None
    else:
        assert p["aarr"] is not None and p["aarr"] <= REPORT_DATE and p["aship"] is not None
        assert p["in_transit"] == 0
CNT_STATE = Counter(p["state"] for p in POS)
assert sum(CNT_STATE.values()) == 186
N_ASSESS = CNT_STATE["考核"]; N_TRANSIT = CNT_STATE["在途"]; N_EXCL = CNT_STATE["剔除"]; N_CANCEL = CNT_STATE["取消"]
print("states:", dict(CNT_STATE), "assessed=", N_ASSESS)

# ---------- 供应商级指标实算 ----------
def supplier_metrics(sid):
    rows = [p for p in POS if p["sid"] == sid and p["state"] == "考核"]
    n = len(rows)
    ontime = [p for p in rows if p["aship"] <= p["ps"]]
    ot_cnt = len(ontime)
    ship_qty_total = sum(p["shipped"] for p in rows)
    ship_qty_ot = sum(p["shipped"] for p in ontime)
    eff_total = sum(p["eff"] for p in rows)
    recv_total = sum(p["received"] for p in rows)
    full = [p for p in rows if p["received"] >= p["eff"]]
    late = []
    for p in rows:
        sd = (p["aship"] - p["ps"]).days
        ad = (p["aarr"] - p["ra"]).days
        p["_sd"], p["_ad"] = max(sd, 0), max(ad, 0)
        if p["_sd"] > 0 or p["_ad"] > 0: late.append(p)
    split_rows = [p for p in rows if p["split"]]
    nonsplit_rows = [p for p in rows if not p["split"]]
    tr_rows = [p for p in POS if p["sid"] == sid and p["state"] == "在途"]
    m = dict(
        n_assess=n, ot_cnt=ot_cnt,
        ot_rate_cnt=ot_cnt / n if n else 0.0,
        ship_qty_total=ship_qty_total, ship_qty_ot=ship_qty_ot,
        ot_rate_qty=(ship_qty_ot / ship_qty_total) if ship_qty_total else 0.0,
        eff_total=eff_total, recv_total=recv_total,
        fill_qty=(recv_total / eff_total) if eff_total else 0.0,
        full_cnt=len(full), fill_cnt=(len(full) / n) if n else 0.0,
        ship_delay_total=sum(p["_sd"] for p in rows),
        arr_delay_total=sum(p["_ad"] for p in rows),
        late_cnt=len(late),
        avg_arr_delay=(sum(p["_ad"] for p in late) / len(late)) if late else 0.0,
        split_cnt=len(split_rows),
        transit_cnt=len(tr_rows),
        transit_qty=sum(p["in_transit"] for p in tr_rows),
        overdue_days_total=sum((REPORT_DATE - p["ra"]).days for p in tr_rows),
        reject_total=sum(p["reject"] for p in rows),
        unfilled_total=sum(p["unfilled"] for p in rows),
    )
    m["grade"] = grade_of(m["ot_rate_cnt"], m["fill_qty"], m["late_cnt"], m["transit_cnt"])
    m["trigger"] = "触发" if m["grade"] in ("C", "D") else "不触发"
    # 分批影响（供应商内）
    def ot_rate_cnt_of(rs):
        if not rs: return None
        return sum(1 for p in rs if p["aship"] <= p["ps"]) / len(rs)
    m["split_ot"] = ot_rate_cnt_of(split_rows)
    m["nonsplit_ot"] = ot_rate_cnt_of(nonsplit_rows)
    return m

SUP_MET = {}
for s in SUPPLIERS:
    SUP_MET[s[0]] = supplier_metrics(s[0])
GRADE_CNT = Counter(m["grade"] for m in SUP_MET.values())
TRIG_CNT = Counter(m["trigger"] for m in SUP_MET.values())
print("grades:", dict(GRADE_CNT), "triggers:", dict(TRIG_CNT))
for s in SUPPLIERS:
    m = SUP_MET[s[0]]
    print(s[0], s[1][:8], "assess", m["n_assess"], "ot%.4f" % m["ot_rate_cnt"],
          "otq%.4f" % m["ot_rate_qty"], "fill%.4f" % m["fill_qty"], "fillc%.4f" % m["fill_cnt"],
          "late", m["late_cnt"], "tr", m["transit_cnt"], "split", m["split_cnt"], "->", m["grade"])
# ---------- 边界安全断言：判定量距阈值须有余量 ----------
for sid, m in SUP_MET.items():
    for b in (OT_D, OT_C, OT_A):
        assert abs(m["ot_rate_cnt"] - b) > 0.004, (sid, "ot", m["ot_rate_cnt"], b)
    for b in (FILL_D, FILL_C, FILL_A):
        assert abs(m["fill_qty"] - b) > 0.002, (sid, "fill", m["fill_qty"], b)
    for b in (OT_D, OT_C, OT_A):
        assert abs(m["ot_rate_qty"] - b) > 0.004, (sid, "otq", m["ot_rate_qty"], b)
# 迟到PO清单（考核口径内 发货延迟>0 或 到货延迟>0）
LATE_POS = [p for p in POS if p["state"] == "考核" and (p["_sd"] > 0 or p["_ad"] > 0)]
assert len(LATE_POS) == sum(m["late_cnt"] for m in SUP_MET.values())
# 全局指标
def pool_metrics(rows):
    n = len(rows)
    ot = [p for p in rows if p["aship"] <= p["ps"]]
    late = [p for p in rows if max((p["aship"]-p["ps"]).days,0) > 0 or max((p["aarr"]-p["ra"]).days,0) > 0]
    eff = sum(p["eff"] for p in rows); recv = sum(p["received"] for p in rows)
    ship = sum(p["shipped"] for p in rows); ship_ot = sum(p["shipped"] for p in ot)
    full = sum(1 for p in rows if p["received"] >= p["eff"])
    return dict(n=n, ot_cnt=len(ot), ot_rate_cnt=len(ot)/n if n else 0,
                ot_rate_qty=(ship_ot/ship) if ship else 0,
                fill_qty=(recv/eff) if eff else 0, fill_cnt=(full/n) if n else 0,
                ship_delay=sum(max((p["aship"]-p["ps"]).days,0) for p in rows),
                arr_delay=sum(max((p["aarr"]-p["ra"]).days,0) for p in rows),
                late_cnt=len(late), recv=recv, eff=eff, ship=ship)
ASSESS_ROWS = [p for p in POS if p["state"] == "考核"]
TRANSIT_ROWS = [p for p in POS if p["state"] == "在途"]
EXCL_ROWS = [p for p in POS if p["state"] == "剔除"]
CANCEL_ROWS = [p for p in POS if p["state"] == "取消"]
POOL = pool_metrics(ASSESS_ROWS)
SPLIT_ROWS = [p for p in ASSESS_ROWS if p["split"]]
NSPLIT_ROWS = [p for p in ASSESS_ROWS if not p["split"]]
POOL_SPLIT = pool_metrics(SPLIT_ROWS); POOL_NSPLIT = pool_metrics(NSPLIT_ROWS)
print("pool:", {k: (round(v,4) if isinstance(v,float) else v) for k,v in POOL.items()})
print("split ot_cnt_rate=%.4f n=%d | nonsplit=%.4f n=%d" % (
    POOL_SPLIT["ot_rate_cnt"], POOL_SPLIT["n"], POOL_NSPLIT["ot_rate_cnt"], POOL_NSPLIT["n"]))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUMF, PCT6, INT, DAYF = '#,##0', '0.000000%', '#,##0', '0'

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
            if isinstance(v,str): ve.text = v
            elif isinstance(v,(date,datetime)): ve.text = repr(float(to_excel(v)))
            else: ve.text = repr(float(v))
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
def split_args(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == ',' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return [p.strip() for p in parts]
def match_paren(expr,open_idx):
    depth=0; in_string=False; i=open_idx
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')':
                depth -= 1
                if depth == 0: return i
        i += 1
    return -1
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    expr=expr.strip()
    # 惰性 IF：整个表达式为 IF(...) 时只求值被选分支（避免空日期参与算术）
    if expr[:3].upper() == 'IF(':
        p = expr.index('(')
        q = match_paren(expr, p)
        if q == len(expr) - 1:
            args = split_args(expr[p+1:q])
            cond = eval_excel_expr(args[0],wb,cache,stack,current_sheet)
            if len(args) < 2: return 0
            pick = args[1] if cond else (args[2] if len(args) > 2 else '0')
            return eval_excel_expr(pick,wb,cache,stack,current_sheet)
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'NOT':lambda v:not v,
         'ISBLANK':lambda v: v is None or v=='','ROUND':xl_round,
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
        if isinstance(got,(date,datetime)): got=float(to_excel(got))
        if isinstance(expected,(date,datetime)): expected=float(to_excel(expected))
        if got is None and expected is None: continue
        if got is None or expected is None:
            errors.append((sheet,coord,expected,got,formula)); continue
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：交付指标核算任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核算任务书",f"{ENTITY} · 供应商交付指标核算任务书",["项目","内容"],[
 ["核算主体",f"{COMPANY}（品牌：{ENTITY}）采购与供应链条线"],["核算对象","12家核心供应商2026年Q4采购订单（PO）交付表现"],
 ["覆盖范围","纸尿裤/湿巾/洗护/辅食/喂养器具5大品类，186张PO"],["报告基准日",REPORT_DATE.isoformat()],
 ["考核窗口","PO归属口径=要求到货日落在2026-10-01至2026-12-31（含首尾日）"],["输出","供应商交付指标核算报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"考核口径界定",f"{ENTITY} · 考核口径与在途口径界定",["口径","判定规则","说明"],[
 ["取消口径","取消数量=订购数量（全额取消）","不进入任何指标分母，登记取消台账；部分取消（取消<订购）不触发本口径"],
 ["剔除口径","取消数量<订购数量 且 考核剔除原因非空","不进入考核与在途统计，登记剔除台账（含原因与审批）；剔除优先于在途判定"],
 ["在途口径","上述两者均不满足 且 实际到货日为空（截至基准日未完成到货闭环）","不进入考核分母；单列在途台账：在途数量、逾期天数=报告基准日-要求到货日"],
 ["考核口径","上述三者均不满足（实际到货日≤报告基准日已闭环）","进入准时发货率/订单满足率/延迟天数统计分母"],
 ["口径优先级","取消→剔除→在途→考核","逐PO唯一归属，互斥且完备覆盖186张PO"],
 ["在途说明","在途PO含已发货在途与未发货未到两类","已发货在途：在途数量=发货数量；未发货：发货/在途均为0"],
 ["逾期说明","在途PO的要求到货日均早于报告基准日","逾期天数=报告基准日-要求到货日，均>0"],
 ["数量恒等式","有效订购=订购-取消=收货+在途+验收扣减+未交付余量","验收扣减=发货-收货-在途≥0；未交付余量=有效订购-发货≥0"]],
 [16,52,72])
sheet_table(wb,"指标口径",f"{ENTITY} · 交付指标计算口径",["指标","计算口径","说明"],[
 ["准时发货（PO级）","实际发货日≤承诺发货日","分批交付按末批发货完成日判定；仅考核口径PO参与"],
 ["准时发货率-笔数","准时发货PO数÷考核PO数","PO级二值判定"],
 ["准时发货率-数量","及时PO发货数量合计÷考核PO发货数量合计","按发货数量加权"],
 ["订单满足率-数量","收货数量合计÷(订购数量-取消数量)合计","分母为有效订购量，验收扣减与短装均拉低满足率"],
 ["订单满足率-笔数","收货数量≥有效订购数量的PO数÷考核PO数","全量满足口径"],
 ["发货延迟天数","max(实际发货日-承诺发货日,0)","PO级天数，考核口径合计列示"],
 ["到货延迟天数","max(实际到货日-要求到货日,0)","PO级天数；发货延迟可传导为到货延迟"],
 ["迟到PO","考核口径内发货延迟>0或到货延迟>0","任一延迟即列入迟到清单"],
 ["分批交付影响","分批PO与非分批PO的准时发货率-笔数、延迟天数、满足率对比","分批交付标记=1为分批"],
 ["逾期在途天数","报告基准日-要求到货日","仅在途口径PO统计"]],
 [20,56,72])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["PO总数","186张PO","逐PO唯一归属四类口径"],
 ["口径闭合","考核+在途+剔除+取消=186","四类互斥且完备"],
 ["供应商覆盖","12家供应商全覆盖","逐项判定=12行"],
 ["数量勾稽","每PO：有效订购=收货+在途+验收扣减+未交付余量","分项合计=合计，差异=0"],
 ["指标闭合","迟到PO清单行数=各供应商迟到PO数合计","清单与汇总一致"],
 ["等级闭合","A/B/C/D四级分布合计=12","互斥判定"],
 ["金额/数量精度","数量为整数；比率保留6位小数","百分比0.000000%格式"]],
 [18,44,60])
wb.save(os.path.join(ATT,"附件01_交付指标核算任务书与口径规则.xlsx"))

# 附件02：供应商与品类主数据台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sup_rows=[]
for i,(sid,name,cat,n,ot,sp,rp,ds,tn,sb) in enumerate(SUPPLIERS):
    sup_rows.append([sid,name,cat,CONTACTS[i],f"138{2000+i*7:04d}{1000+i*13:04d}"[:11],
                     f"HT-2026-{300+i:03d}","2025-01-01","核心供应商"])
sheet_table(wb,"供应商主数据",f"{ENTITY} · 12家核心供应商主数据台账",
 ["供应商ID","供应商名称","主营品类","联系人","联系电话","合同编号","合作开始日期","备注"],
 sup_rows,[12,30,12,12,16,16,14,14],{7:"yyyy-mm-dd"},
 ["供应商按主营品类归口；PO的品类字段取自供应商主营品类。"])
sheet_table(wb,"品类字典",f"{ENTITY} · 5大品类字典",["品类","品类代码","说明"],[
 ["纸尿裤","NP","婴幼儿纸尿裤/拉拉裤"],["湿巾","SJ","婴童湿巾/棉柔巾"],
 ["洗护","XH","婴童洗发沐浴/护肤"],["辅食","FS","婴幼儿辅食/奶粉"],
 ["喂养器具","YN","奶瓶/吸管杯/餐具"]],[12,12,44])
sheet_table(wb,"PO字段字典",f"{ENTITY} · PO交付明细字段字典",["字段","含义","口径说明"],[
 ["PO编号","采购订单唯一编号","PO2026Q4-XXXX序列"],
 ["承诺发货日","供应商承诺的发货完成日","分批交付按末批完成日"],
 ["实际发货日","实际发货完成日","未发货为空"],
 ["要求到货日","仓库要求到货日","PO归属Q4的判定字段"],
 ["实际到货日","实际到货完成日","未闭环为空（在途口径）"],
 ["订购数量","PO订购总量","单位：件/箱（按品类）"],
 ["发货数量","供应商实际发货总量","≤有效订购"],
 ["收货数量","到货验收合格入库量","≤发货数量"],
 ["取消数量","取消数量","=订购数量为全额取消"],
 ["在途数量","已发货未到货数量","在途口径=发货-收货"],
 ["分批交付标记","1=分批交付，0=一次性交付","供应商履约方式标记"],
 ["考核剔除原因","非空则该PO不进入考核","客户改单/不可抗力/质量召回等"],
 ["供应商确认记录","供应商对交期的确认状态","已确认/已确认延期/未确认/已确认取消"]],
 [18,30,64])
wb.save(os.path.join(ATT,"附件02_供应商与品类主数据台账.xlsx"))

# 附件03：Q4 PO交付明细台账（186行×17列，纯输入）
wb=openpyxl.Workbook(); wb.remove(wb.active)
po_rows=[]
for p in POS:
    po_rows.append([p["id"],p["sid"],p["sname"],p["cat"],p["mat"],p["ordered"],
                    p["shipped"],p["received"],p["cancelled"],p["in_transit"],
                    p["ps"],p["aship"],p["ra"],p["aarr"],p["split"],p["excl"] or None,p["confirm"]])
sheet_table(wb,"PO交付明细",f"{ENTITY} · 2026Q4 PO交付明细台账（186张）",
 ["PO编号","供应商ID","供应商名称","品类","物料编码","订购数量","发货数量","收货数量","取消数量","在途数量",
  "承诺发货日","实际发货日","要求到货日","实际到货日","分批交付标记","考核剔除原因","供应商确认记录"],
 po_rows,[14,10,24,10,14,11,11,11,10,10,13,13,13,13,12,20,12],
 {11:"yyyy-mm-dd",12:"yyyy-mm-dd",13:"yyyy-mm-dd",14:"yyyy-mm-dd"},
 ["数量为0表示无该项发生；实际发货日/实际到货日为空表示未发货/未到货闭环。"])
wb.save(os.path.join(ATT,"附件03_Q4_PO交付明细台账.xlsx"))

# 附件04：供应商确认与剔除审批记录
wb=openpyxl.Workbook(); wb.remove(wb.active)
conf_rows=[]
for p in POS:
    if p["state"] == "取消":
        stage, cdate, result, note = "取消确认", p["ra"] - timedelta(days=18), "确认取消", "需求取消，供应商确认为零星单"
    elif p["state"] == "在途":
        if p["shipped"] > 0:
            stage, cdate, result, note = "延期确认", (p["aship"] or p["ps"]) - timedelta(days=1), "确认延期", "供应商反馈产能排期调整，已确认延期交付"
        else:
            stage, cdate, result, note = "发货确认", p["ps"] - timedelta(days=4), "未回复", "供应商未回复发货确认，按未确认口径记录"
    elif p["state"] == "剔除":
        stage, cdate, result, note = "到货确认", (p["aarr"] or p["ra"]) - timedelta(days=2), "确认一致", "到货确认一致；该PO另有考核剔除审批"
    else:
        ship_late = p["aship"] > p["ps"]; arr_late = (p["aarr"] - p["ra"]).days > 0
        if p["confirm"] == "未确认":
            stage, cdate, result, note = "发货确认", p["ps"] - timedelta(days=4), "未回复", "供应商未回复确认记录"
        elif p["confirm"] == "已确认延期":
            stage, cdate, result, note = "延期确认", (p["aship"] or p["ps"]) - timedelta(days=1), "确认延期", "供应商确认延期交付，原始承诺日不变"
        else:
            stage, cdate, result, note = "发货确认", p["ps"] - timedelta(days=4), "确认一致", "供应商确认按承诺发货"
    conf_rows.append([p["id"],p["sid"],stage,cdate,CONTACTS[p["si"]],result,note])
sheet_table(wb,"确认记录明细",f"{ENTITY} · 供应商确认记录明细（186张PO）",
 ["PO编号","供应商ID","确认环节","确认日期","确认人","确认结果","备注"],
 conf_rows,[14,10,12,13,12,12,52],{4:"yyyy-mm-dd"},
 ["确认记录为供应商侧回执留痕；未回复/确认延期不改变PO原始承诺口径。"])
excl_rows=[[p["id"],p["sid"],p["cat"],p["excl"],"采购经理·周敏","采购总监·何斌",
            p["ra"] - timedelta(days=6),"同意剔除","剔除后不进入考核与在途统计分母"] for p in EXCL_ROWS]
sheet_table(wb,"剔除审批记录",f"{ENTITY} · 考核剔除审批记录",
 ["PO编号","供应商ID","品类","剔除原因","申请人","审批人","审批日期","审批结论","备注"],
 excl_rows,[14,10,10,26,16,16,13,12,40],{7:"yyyy-mm-dd"},
 ["每张剔除PO均有书面审批；剔除原因以附件03该PO的考核剔除原因字段为准。"])
wb.save(os.path.join(ATT,"附件04_供应商确认与剔除审批记录.xlsx"))

# 附件05：分级标准与整改触发规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"等级判定矩阵",f"{ENTITY} · 交付等级判定矩阵（互斥，按优先级D→C→A→B）",["等级","判定条件（满足即定级）","含义"],[
 ["D 不合格","准时发货率-笔数<80%；或订单满足率-数量<90%；或迟到PO≥4；或在途PO≥3","启动供应商退出评估，同步寻源备选"],
 ["C 合格","准时发货率-笔数<90%；或订单满足率-数量<95%；或迟到PO≥2；或在途PO≥2（且未达D）","限期整改，30天内复核，未达标升级D"],
 ["A 优秀","准时发货率-笔数≥97%且订单满足率-数量≥99%且迟到PO≤1且在途PO=0","纳入优先供应商名录，季度复核"],
 ["B 良好","未达A且未达C/D","维持合作，针对最弱指标制定小幅改进计划"]],
 [10,80,60])
sheet_table(wb,"整改触发规则",f"{ENTITY} · 整改触发与分级建议规则",["触发情形","处置动作","责任岗位","时限"],[
 ["等级=C","供应商管理专员发出整改通知，明确整改项与量化目标","供应商管理专员","整改启动后30天复核"],
 ["等级=D","启动供应商绩效退出流程：冻结新增PO、寻源备选、清算在途","采购经理+供应链经理","退出评估30天内完成"],
 ["在途PO≥2","逐PO跟进交期，要求供应商提交到货承诺与物流凭证","物流专员","7个工作日内反馈"],
 ["迟到PO≥3","逐PO复盘延迟原因，纳入下一考核期重点核查","供应商开发专员","下次例会通报"],
 ["等级=A","维持现有合作频次与账期，纳入年度优先供应商名录","采购经理","年度复核"]],
 [22,60,22,30])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["PO覆盖","12家供应商×186张PO全覆盖","逐项判定=12行"],
 ["口径分布","考核+在途+剔除+取消=186","四类互斥完备"],
 ["等级分布","A/B/C/D合计=12","互斥判定"],
 ["触发名单","整改触发=等级C或D","名单与等级一一对应"],
 ["迟到清单","清单行数=考核口径迟到PO数合计","与供应商汇总一致"],
 ["勾稽","每PO数量恒等式成立","验收扣减+未交付余量≥0，差异=0"]],
 [18,44,50])
wb.save(os.path.join(ATT,"附件05_交付分级与整改触发规则矩阵.xlsx"))
print("attachments done")

# ---------- deliverable ----------
N_PO = len(POS)                     # 186
PO_LAST = 3 + N_PO                  # 台账数据末行=189
LG = "'PO交付复算台账'"
# 台账列号（1-based）：A PO编号 B 供应商ID C 供应商名称 D 品类 E 物料 F 订购 G 发货 H 收货 I 取消
# J 在途 K 承诺发货 L 实际发货 M 要求到货 N 实际到货 O 分批 P 剔除原因 Q 确认 R 有效订购 S 口径
# T 准时发货 U 发货延迟 V 到货延迟 W 全量满足 X 逾期 Y 拒收 Z 未交付 AA 迟到
def pc(col): return f"{LG}!${get_column_letter(col)}$4:${get_column_letter(col)}${PO_LAST}"
B_,D_,F_,G_,H_,I_,J_,K_,L_,M_,N_,O_,P_,Q_,R_,S_,T_,U_,V_,W_,X_,Y_,Z_,AA_ = (
    pc(2),pc(4),pc(6),pc(7),pc(8),pc(9),pc(10),pc(11),pc(12),pc(13),pc(14),pc(15),
    pc(16),pc(17),pc(18),pc(19),pc(20),pc(21),pc(22),pc(23),pc(24),pc(25),pc(26),pc(27))

# ---------- Sheet1 核算结论总览 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核算结论总览"
ws.cell(1,1,f"{ENTITY} · 供应商交付指标核算报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"考核窗口开始",Q4_START,"yyyy-mm-dd"),(5,"考核窗口结束",Q4_END,"yyyy-mm-dd"),
 (7,"准时发货率-笔数·D线",OT_D,PCT6),(8,"准时发货率-笔数·C线",OT_C,PCT6),(9,"准时发货率-笔数·A线",OT_A,PCT6),
 (10,"订单满足率-数量·D线",FILL_D,PCT6),(11,"订单满足率-数量·C线",FILL_C,PCT6),(12,"订单满足率-数量·A线",FILL_A,PCT6),
 (13,"迟到PO数·D线",LATE_D,INT),(14,"迟到PO数·C线",LATE_C,INT),(15,"迟到PO数·A线",LATE_A,INT),
 (16,"在途PO数·D线",TR_D,INT),(17,"在途PO数·C线",TR_C,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","结果","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
TR="'PO交付复算台账'"; SI="'供应商交付指标'"
LT_N = len(LATE_POS)
ov_rows=[
 ("PO总数",(f"=COUNTA({TR}!A4:A{PO_LAST})",N_PO),INT,"12家供应商2026Q4全部PO"),
 ("考核PO数",(f'=COUNTIF({S_},"考核")',N_ASSESS),INT,"已闭环且无剔除原因"),
 ("在途PO数",(f'=COUNTIF({S_},"在途")',N_TRANSIT),INT,"截至基准日未到货闭环"),
 ("剔除PO数",(f'=COUNTIF({S_},"剔除")',N_EXCL),INT,"考核剔除原因非空"),
 ("取消PO数",(f'=COUNTIF({S_},"取消")',N_CANCEL),INT,"全额取消"),
 ("口径合计校验",("=B21+B22+B23+B24",N_PO),INT,"考核+在途+剔除+取消=186"),
 ("总准时发货率-笔数",(f'=IF(B21=0,0,COUNTIFS({S_},"考核",{T_},1)/B21)',POOL["ot_rate_cnt"]),PCT6,"考核口径PO级判定"),
 ("总准时发货率-数量",(f'=IF(SUMIFS({G_},{S_},"考核")=0,0,SUMIFS({G_},{S_},"考核",{T_},1)/SUMIFS({G_},{S_},"考核"))',POOL["ot_rate_qty"]),PCT6,"按发货数量加权"),
 ("总订单满足率-数量",(f'=IF(SUMIFS({R_},{S_},"考核")=0,0,SUMIFS({H_},{S_},"考核")/SUMIFS({R_},{S_},"考核"))',POOL["fill_qty"]),PCT6,"收货÷有效订购"),
 ("总订单满足率-笔数",(f'=IF(B21=0,0,COUNTIFS({S_},"考核",{W_},1)/B21)',POOL["fill_cnt"]),PCT6,"全量满足PO占比"),
 ("总迟到PO数",(f'=COUNTIFS({S_},"考核",{AA_},1)',POOL["late_cnt"]),INT,"发货或到货延迟>0"),
 ("总发货延迟合计天数",(f"=SUMIFS({U_},{S_},\"考核\")",POOL["ship_delay"]),DAYF,"max(发货-承诺,0)"),
 ("总到货延迟合计天数",(f"=SUMIFS({V_},{S_},\"考核\")",POOL["arr_delay"]),DAYF,"max(到货-要求,0)"),
 ("平均到货延迟天数",("=IF(B30=0,0,B32/B30)",POOL["arr_delay"]/POOL["late_cnt"] if POOL["late_cnt"] else 0),DAYF,"迟到PO平均"),
 ("分批交付PO数",(f'=COUNTIFS({S_},"考核",{O_},1)',len(SPLIT_ROWS)),INT,"分批交付标记=1"),
 ("分批交付占比",("=IF(B21=0,0,B34/B21)",len(SPLIT_ROWS)/N_ASSESS),PCT6,"考核口径内占比"),
 ("分批准时率-笔数",(f'=IF(B34=0,0,COUNTIFS({S_},"考核",{O_},1,{T_},1)/B34)',POOL_SPLIT["ot_rate_cnt"]),PCT6,"分批PO准时发货率"),
 ("非分批准时率-笔数",(f'=IF(B21-B34=0,0,COUNTIFS({S_},"考核",{O_},0,{T_},1)/(B21-B34))',POOL_NSPLIT["ot_rate_cnt"]),PCT6,"一次性交付PO准时发货率"),
 ("分批影响差",("=B36-B37",POOL_SPLIT["ot_rate_cnt"]-POOL_NSPLIT["ot_rate_cnt"]),PCT6,"分批-非分批（百分点差）"),
 ("在途数量合计",(f'=SUMIFS({J_},{S_},"在途")',sum(p["in_transit"] for p in TRANSIT_ROWS)),INT,"已发货未到货数量"),
 ("逾期天数合计",(f'=SUMIFS({X_},{S_},"在途")',sum((REPORT_DATE-p["ra"]).days for p in TRANSIT_ROWS)),DAYF,"基准日-要求到货日"),
 ("逾期平均天数",("=IF(B22=0,0,B40/B22)",sum((REPORT_DATE-p["ra"]).days for p in TRANSIT_ROWS)/N_TRANSIT if N_TRANSIT else 0),DAYF,"在途PO平均逾期"),
 ("验收扣减合计（考核）",(f'=SUMIFS({Y_},{S_},"考核")',sum(p["reject"] for p in ASSESS_ROWS)),INT,"发货-收货-在途"),
 ("未交付余量合计（考核）",(f'=SUMIFS({Z_},{S_},"考核")',sum(p["unfilled"] for p in ASSESS_ROWS)),INT,"有效订购-发货"),
 ("等级A供应商数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"A")',GRADE_CNT["A"]),INT,"交付等级A"),
 ("等级B供应商数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"B")',GRADE_CNT["B"]),INT,"交付等级B"),
 ("等级C供应商数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"C")',GRADE_CNT["C"]),INT,"交付等级C"),
 ("等级D供应商数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"D")',GRADE_CNT["D"]),INT,"交付等级D"),
 ("等级合计校验",("=B44+B45+B46+B47",12),INT,"A+B+C+D=12"),
 ("整改触发供应商数",(f'=COUNTIF({SI}!$AC$4:$AC$15,"触发")',TRIG_CNT["触发"]),INT,"等级C或D触发"),
 ("迟到PO清单行数",(f"=COUNTA('迟到PO清单'!A4:A{3+LT_N})",LT_N),INT,"与供应商迟到合计一致"),
]
for i,(name,(fml,exp),fmt,note) in enumerate(ov_rows,20):
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=fmt); put(ws,i,3,note)
# 品类汇总
put(ws,52,1,"品类汇总",bold=True); ws.merge_cells("A52:D52")
for j,h in enumerate(["品类","考核PO数","准时发货率-笔数","订单满足率-数量","迟到PO数"],1): put(ws,53,j,h,bold=True,fill=HDR)
for k,cat in enumerate(CATS):
    rr=54+k; crows=[p for p in ASSESS_ROWS if p["cat"]==cat]
    cm=pool_metrics(crows)
    put(ws,rr,1,cat)
    put(ws,rr,2,(f'=COUNTIFS({D_},"{cat}",{S_},"考核")',cm["n"]),fmt=INT)
    put(ws,rr,3,(f'=IF(B{rr}=0,0,COUNTIFS({D_},"{cat}",{S_},"考核",{T_},1)/B{rr})',cm["ot_rate_cnt"]),fmt=PCT6)
    put(ws,rr,4,(f'=IF(SUMIFS({R_},{D_},"{cat}",{S_},"考核")=0,0,SUMIFS({H_},{D_},"{cat}",{S_},"考核")/SUMIFS({R_},{D_},"{cat}",{S_},"考核"))',cm["fill_qty"]),fmt=PCT6)
    put(ws,rr,5,(f'=COUNTIFS({D_},"{cat}",{S_},"考核",{AA_},1)',cm["late_cnt"]),fmt=INT)
autowidth(ws,[30,16,56]); wrap_all(ws,1)

# ---------- Sheet2 PO交付复算台账 ----------
ws=wb.create_sheet("PO交付复算台账")
ph=["PO编号","供应商ID","供应商名称","品类","物料编码","订购数量","发货数量","收货数量","取消数量","在途数量",
    "承诺发货日","实际发货日","要求到货日","实际到货日","分批交付标记","考核剔除原因","供应商确认记录",
    "有效订购量","口径标记","准时发货标记","发货延迟天数","到货延迟天数","全量满足标记","逾期天数","拒收扣减量","未交付余量","迟到标记"]
ws.cell(1,1,f"{ENTITY} · PO交付复算台账（186张，含口径标记与延迟计算列）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
for p in POS:
    r=p["gi"]+4
    eff=p["ordered"]-p["cancelled"]
    sd=(p["aship"]-p["ps"]).days if p["aship"] else 0
    ad=(p["aarr"]-p["ra"]).days if p["aarr"] else 0
    ship_d=max(sd,0); arr_d=max(ad,0)
    tflag=1 if (p["state"]=="考核" and p["aship"]<=p["ps"]) else 0
    wflag=1 if (p["state"]=="考核" and p["received"]>=eff) else 0
    overdue=(REPORT_DATE-p["ra"]).days if p["state"]=="在途" else 0
    reject=p["shipped"]-p["received"]-p["in_transit"]
    unfilled=eff-p["shipped"]
    lateflag=1 if (p["state"]=="考核" and (ship_d>0 or arr_d>0)) else 0
    vals=[p["id"],p["sid"],p["sname"],p["cat"],p["mat"],p["ordered"],p["shipped"],p["received"],
          p["cancelled"],p["in_transit"],p["ps"],p["aship"],p["ra"],p["aarr"],p["split"],
          p["excl"] or None,p["confirm"],
          (f"=F{r}-I{r}",eff),
          (f'=IF(I{r}>=F{r},"取消",IF(NOT(ISBLANK(P{r})),"剔除",IF(ISBLANK(N{r}),"在途","考核")))',p["state"]),
          (f'=IF(S{r}="考核",IF(L{r}<=K{r},1,0),0)',tflag),
          (f"=IF(ISBLANK(L{r}),0,MAX(L{r}-K{r},0))",ship_d),
          (f"=IF(ISBLANK(N{r}),0,MAX(N{r}-M{r},0))",arr_d),
          (f'=IF(AND(S{r}="考核",H{r}>=R{r}),1,0)',wflag),
          (f"=IF(S{r}=\"在途\",MAX('核算结论总览'!$B$3-M{r},0),0)",overdue),
          (f"=G{r}-H{r}-J{r}",reject),
          (f"=R{r}-G{r}",unfilled),
          (f'=IF(AND(S{r}="考核",OR(U{r}>0,V{r}>0)),1,0)',lateflag)]
    fmts={6:INT,7:INT,8:INT,9:INT,10:INT,11:"yyyy-mm-dd",12:"yyyy-mm-dd",13:"yyyy-mm-dd",14:"yyyy-mm-dd",
          15:INT,18:INT,20:INT,21:DAYF,22:DAYF,23:INT,24:DAYF,25:INT,26:INT,27:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,191,1,"口径标记：取消→剔除→在途→考核逐PO唯一归属；在途PO实际发货日可空（未发货），考核PO必有实际发货/到货日。",)
ws.cell(191,1).font=NF; ws.merge_cells("A191:AA191")
autowidth(ws,[14,10,22,10,14,11,11,11,10,10,12,12,12,12,10,20,12,11,10,10,11,11,12,10,11,11,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- Sheet3 供应商交付指标 ----------
ws=wb.create_sheet("供应商交付指标")
dh=["供应商ID","供应商名称","品类","考核PO数","在途PO数","剔除PO数","取消PO数","准时发货笔数","准时发货率-笔数",
    "考核发货数量合计","及时发货数量合计","准时发货率-数量","有效订购合计","收货合计","订单满足率-数量",
    "全量满足笔数","订单满足率-笔数","发货延迟合计天数","到货延迟合计天数","迟到PO数","平均到货延迟天数",
    "分批PO数","分批占比","在途数量合计","逾期天数合计","验收扣减合计","未交付余量合计","交付等级","整改触发","分级建议"]
ws.cell(1,1,f"{ENTITY} · 12家供应商交付指标核算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
def suggest(sid,m):
    g=m["grade"]
    if g=="A":
        return (f'评为A级：准时发货率-笔数{m["ot_rate_cnt"]*100:.2f}%（≥{OT_A*100:.0f}%）、订单满足率-数量{m["fill_qty"]*100:.2f}%'
                f'（≥{FILL_A*100:.0f}%）、迟到PO{m["late_cnt"]}个、在途PO{m["transit_cnt"]}个；纳入优先供应商名录，季度复核。')
    weak=[]
    if m["ot_rate_cnt"]<OT_C: weak.append(f'准时发货率-笔数{m["ot_rate_cnt"]*100:.2f}%低于C线{OT_C*100:.0f}%')
    elif m["ot_rate_cnt"]<OT_A: weak.append(f'准时发货率-笔数{m["ot_rate_cnt"]*100:.2f}%未达A线{OT_A*100:.0f}%')
    if m["fill_qty"]<FILL_C: weak.append(f'订单满足率-数量{m["fill_qty"]*100:.2f}%低于C线{FILL_C*100:.0f}%')
    elif m["fill_qty"]<FILL_A: weak.append(f'订单满足率-数量{m["fill_qty"]*100:.2f}%未达A线{FILL_A*100:.0f}%')
    if m["late_cnt"]>=LATE_C: weak.append(f'迟到PO{m["late_cnt"]}个（≥{LATE_C}触发C）')
    elif m["late_cnt"]>LATE_A: weak.append(f'迟到PO{m["late_cnt"]}个（A线要求≤{LATE_A}）')
    if m["transit_cnt"]>=TR_C: weak.append(f'在途PO{m["transit_cnt"]}个（≥{TR_C}触发C）')
    elif m["transit_cnt"]>0: weak.append(f'在途PO{m["transit_cnt"]}个（A线要求=0）')
    wtxt="；".join(weak) if weak else "整体指标接近A级"
    if g=="B": return f'评为B级：{wtxt}，建议针对最弱指标制定小幅改进计划并纳入下季度重点跟踪。'
    if g=="C": return f'评为C级：{wtxt}，限期30天整改并提交量化改进计划，复核未达标升级D级评估。'
    return f'评为D级：{wtxt}，启动供应商绩效退出流程，冻结新增PO并同步启动备选供应商寻源。'
GRADE_F = ("=IF(OR(I{r}<'核算结论总览'!$B$7,O{r}<'核算结论总览'!$B$10,T{r}>='核算结论总览'!$B$13,E{r}>='核算结论总览'!$B$16),\"D\","
           "IF(OR(I{r}<'核算结论总览'!$B$8,O{r}<'核算结论总览'!$B$11,T{r}>='核算结论总览'!$B$14,E{r}>='核算结论总览'!$B$17),\"C\","
           "IF(AND(I{r}>='核算结论总览'!$B$9,O{r}>='核算结论总览'!$B$12,T{r}<='核算结论总览'!$B$15,E{r}=0),\"A\",\"B\")))")
for si,(sid,name,cat,n_po,*_rest) in enumerate(SUPPLIERS):
    r=4+si; m=SUP_MET[sid]
    vals=[sid,name,cat,
      (f'=COUNTIFS({B_},A{r},{S_},"考核")',m["n_assess"]),
      (f'=COUNTIFS({B_},A{r},{S_},"在途")',m["transit_cnt"]),
      (f'=COUNTIFS({B_},A{r},{S_},"剔除")',sum(1 for p in POS if p["sid"]==sid and p["state"]=="剔除")),
      (f'=COUNTIFS({B_},A{r},{S_},"取消")',sum(1 for p in POS if p["sid"]==sid and p["state"]=="取消")),
      (f'=COUNTIFS({B_},A{r},{S_},"考核",{T_},1)',m["ot_cnt"]),
      (f"=IF(D{r}=0,0,H{r}/D{r})",m["ot_rate_cnt"]),
      (f'=SUMIFS({G_},{B_},A{r},{S_},"考核")',m["ship_qty_total"]),
      (f'=SUMIFS({G_},{B_},A{r},{S_},"考核",{T_},1)',m["ship_qty_ot"]),
      (f"=IF(J{r}=0,0,K{r}/J{r})",m["ot_rate_qty"]),
      (f'=SUMIFS({R_},{B_},A{r},{S_},"考核")',m["eff_total"]),
      (f'=SUMIFS({H_},{B_},A{r},{S_},"考核")',m["recv_total"]),
      (f"=IF(M{r}=0,0,N{r}/M{r})",m["fill_qty"]),
      (f'=COUNTIFS({B_},A{r},{S_},"考核",{W_},1)',m["full_cnt"]),
      (f"=IF(D{r}=0,0,P{r}/D{r})",m["fill_cnt"]),
      (f'=SUMIFS({U_},{B_},A{r},{S_},"考核")',m["ship_delay_total"]),
      (f'=SUMIFS({V_},{B_},A{r},{S_},"考核")',m["arr_delay_total"]),
      (f'=COUNTIFS({B_},A{r},{S_},"考核",{AA_},1)',m["late_cnt"]),
      (f"=IF(T{r}=0,0,S{r}/T{r})",m["avg_arr_delay"]),
      (f'=COUNTIFS({B_},A{r},{S_},"考核",{O_},1)',m["split_cnt"]),
      (f"=IF(D{r}=0,0,V{r}/D{r})",m["split_cnt"]/m["n_assess"] if m["n_assess"] else 0),
      (f'=SUMIFS({J_},{B_},A{r},{S_},"在途")',m["transit_qty"]),
      (f'=SUMIFS({X_},{B_},A{r},{S_},"在途")',m["overdue_days_total"]),
      (f'=SUMIFS({Y_},{B_},A{r},{S_},"考核")',m["reject_total"]),
      (f'=SUMIFS({Z_},{B_},A{r},{S_},"考核")',m["unfilled_total"]),
      (GRADE_F.format(r=r),m["grade"]),
      (f'=IF(OR(AB{r}="C",AB{r}="D"),"触发","不触发")',m["trigger"]),
      suggest(sid,m)]
    fmts={4:INT,5:INT,6:INT,7:INT,8:PCT6,10:INT,11:INT,12:PCT6,13:INT,14:INT,15:PCT6,16:INT,17:PCT6,
          18:DAYF,19:DAYF,20:INT,21:DAYF,22:INT,23:PCT6,24:INT,25:DAYF,26:INT,27:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
# 品类汇总块
put(ws,19,1,"品类汇总",bold=True); ws.merge_cells("A19:E19")
for j,h in enumerate(["品类","考核PO数","准时发货率-笔数","订单满足率-数量","迟到PO数"],1): put(ws,20,j,h,bold=True,fill=HDR)
for k,cat in enumerate(CATS):
    rr=21+k; crows=[p for p in ASSESS_ROWS if p["cat"]==cat]; cm=pool_metrics(crows)
    put(ws,rr,1,cat)
    put(ws,rr,2,(f'=COUNTIFS({D_},"{cat}",{S_},"考核")',cm["n"]),fmt=INT)
    put(ws,rr,3,(f'=IF(B{rr}=0,0,COUNTIFS({D_},"{cat}",{S_},"考核",{T_},1)/B{rr})',cm["ot_rate_cnt"]),fmt=PCT6)
    put(ws,rr,4,(f'=IF(SUMIFS({R_},{D_},"{cat}",{S_},"考核")=0,0,SUMIFS({H_},{D_},"{cat}",{S_},"考核")/SUMIFS({R_},{D_},"{cat}",{S_},"考核"))',cm["fill_qty"]),fmt=PCT6)
    put(ws,rr,5,(f'=COUNTIFS({D_},"{cat}",{S_},"考核",{AA_},1)',cm["late_cnt"]),fmt=INT)
autowidth(ws,[10,26,10,10,10,10,10,12,12,14,14,12,13,12,12,12,12,14,14,10,12,10,10,12,12,13,13,13,10,10,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- Sheet4 迟到PO清单 ----------
ws=wb.create_sheet("迟到PO清单")
lh=["PO编号","供应商ID","品类","承诺发货日","实际发货日","发货延迟天数","要求到货日","实际到货日","到货延迟天数","迟到类型","发货数量","分批交付标记","供应商确认记录"]
ws.cell(1,1,f"{ENTITY} · 迟到PO清单（考核口径内发货或到货延迟>0，共{LT_N}张）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
LATE_POS.sort(key=lambda p:(p["si"],p["gi"]))
for i,p in enumerate(LATE_POS):
    r=4+i; rp=p["gi"]+4
    vals=[(f"={TR}!A{rp}",p["id"]),(f"={TR}!B{rp}",p["sid"]),(f"={TR}!D{rp}",p["cat"]),
          (f"={TR}!K{rp}",p["ps"]),(f"={TR}!L{rp}",p["aship"]),
          (f"={TR}!U{rp}",max((p["aship"]-p["ps"]).days,0)),
          (f"={TR}!M{rp}",p["ra"]),(f"={TR}!N{rp}",p["aarr"]),
          (f"={TR}!V{rp}",max((p["aarr"]-p["ra"]).days,0)),
          (f'=IF(AND(F{r}>0,I{r}>0),"发货+到货双迟",IF(F{r}>0,"发货迟","到货迟"))',
           "发货+到货双迟" if (max((p["aship"]-p["ps"]).days,0)>0 and max((p["aarr"]-p["ra"]).days,0)>0) else ("发货迟" if max((p["aship"]-p["ps"]).days,0)>0 else "到货迟")),
          (f"={TR}!G{rp}",p["shipped"]),(f"={TR}!O{rp}",p["split"]),(f"={TR}!Q{rp}",p["confirm"])]
    fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:DAYF,7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:DAYF,11:INT,12:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,4+LT_N+1,1,"合计",bold=True)
put(ws,4+LT_N+1,6,(f"=SUM(F4:F{3+LT_N})",sum(max((p['aship']-p['ps']).days,0) for p in LATE_POS)),fmt=DAYF,bold=True)
put(ws,4+LT_N+1,9,(f"=SUM(I4:I{3+LT_N})",sum(max((p['aarr']-p['ra']).days,0) for p in LATE_POS)),fmt=DAYF,bold=True)
autowidth(ws,[14,10,10,12,12,12,12,12,12,16,11,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- Sheet5 在途与例外登记 ----------
ws=wb.create_sheet("在途与例外登记")
ws.cell(1,1,f"{ENTITY} · 在途与例外PO登记").font=TF; ws.merge_cells("A1:L1")
def reg_header(row,cols):
    for j,h in enumerate(cols,1): put(ws,row,j,h,bold=True,fill=HDR)
put(ws,3,1,"一、在途口径PO（截至报告基准日未到货闭环，不进入考核分母）",bold=True); ws.merge_cells("A3:L3")
reg_header(4,["PO编号","供应商ID","品类","要求到货日","实际发货日","发货数量","在途数量","订购数量","取消数量","逾期天数","确认记录","备注"])
tr_sorted=sorted(TRANSIT_ROWS,key=lambda p:p["gi"])
for i,p in enumerate(tr_sorted):
    r=5+i; rp=p["gi"]+4
    note="在途-已发货" if p["shipped"]>0 else "在途-未发货"
    vals=[(f"={TR}!A{rp}",p["id"]),(f"={TR}!B{rp}",p["sid"]),(f"={TR}!D{rp}",p["cat"]),
          (f"={TR}!M{rp}",p["ra"]),((f"={TR}!L{rp}",p["aship"]) if p["aship"] is not None else None),(f"={TR}!G{rp}",p["shipped"]),
          (f"={TR}!J{rp}",p["in_transit"]),(f"={TR}!F{rp}",p["ordered"]),(f"={TR}!I{rp}",p["cancelled"]),
          (f"={TR}!X{rp}",(REPORT_DATE-p["ra"]).days),(f"={TR}!Q{rp}",p["confirm"]),note]
    fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:INT,10:DAYF}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
r0=5+len(tr_sorted)+1
put(ws,r0,1,"二、考核剔除PO（考核剔除原因非空，不进入考核与在途统计）",bold=True); ws.merge_cells(f"A{r0}:L{r0}")
reg_header(r0+1,["PO编号","供应商ID","品类","剔除原因","要求到货日","实际到货日","订购数量","发货数量","收货数量","确认记录","审批结论","备注"])
ex_sorted=sorted(EXCL_ROWS,key=lambda p:p["gi"])
for i,p in enumerate(ex_sorted):
    r=r0+2+i; rp=p["gi"]+4
    vals=[(f"={TR}!A{rp}",p["id"]),(f"={TR}!B{rp}",p["sid"]),(f"={TR}!D{rp}",p["cat"]),
          (f"={TR}!P{rp}",p["excl"]),(f"={TR}!M{rp}",p["ra"]),(f"={TR}!N{rp}",p["aarr"]),
          (f"={TR}!F{rp}",p["ordered"]),(f"={TR}!G{rp}",p["shipped"]),(f"={TR}!H{rp}",p["received"]),
          (f"={TR}!Q{rp}",p["confirm"]),"同意剔除","剔除后不进入考核与在途统计分母"]
    fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:INT,8:INT,9:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
r1=r0+2+len(ex_sorted)+1
put(ws,r1,1,"三、取消PO（取消数量=订购数量，全额取消）",bold=True); ws.merge_cells(f"A{r1}:L{r1}")
reg_header(r1+1,["PO编号","供应商ID","品类","订购数量","取消数量","要求到货日","确认记录","备注","","","",""])
ca_sorted=sorted(CANCEL_ROWS,key=lambda p:p["gi"])
for i,p in enumerate(ca_sorted):
    r=r1+2+i; rp=p["gi"]+4
    vals=[(f"={TR}!A{rp}",p["id"]),(f"={TR}!B{rp}",p["sid"]),(f"={TR}!D{rp}",p["cat"]),
          (f"={TR}!F{rp}",p["ordered"]),(f"={TR}!I{rp}",p["cancelled"]),(f"={TR}!M{rp}",p["ra"]),
          (f"={TR}!Q{rp}",p["confirm"]),"全额取消，不进入任何指标分母"]
    fmts={4:INT,5:INT,6:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[14,10,10,13,13,11,11,11,11,11,12,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- Sheet6 分级建议与整改触发 ----------
ws=wb.create_sheet("分级建议与整改触发")
sh=["供应商ID","供应商名称","品类","交付等级","整改触发","准时发货率-笔数","订单满足率-数量","迟到PO数","在途PO数","分级建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 供应商分级建议与整改触发名单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
OWNER_DL={"A":("采购经理","年度复核"),"B":("供应商管理专员","下次月度例会跟进"),
          "C":("供应商管理专员","整改启动后30天复核"),"D":("采购经理+供应链经理","退出评估30天内完成")}
for si,(sid,name,cat,*_r) in enumerate(SUPPLIERS):
    r=4+si; ir=4+si; m=SUP_MET[sid]
    owner,ddl=OWNER_DL[m["grade"]]
    vals=[(f"={SI}!A{ir}",sid),(f"={SI}!B{ir}",name),(f"={SI}!C{ir}",cat),
          (f"={SI}!AB{ir}",m["grade"]),(f"={SI}!AC{ir}",m["trigger"]),
          (f"={SI}!I{ir}",m["ot_rate_cnt"]),(f"={SI}!O{ir}",m["fill_qty"]),
          (f"={SI}!T{ir}",m["late_cnt"]),(f"={SI}!E{ir}",m["transit_cnt"]),
          (f"={SI}!AD{ir}",suggest(sid,m)),owner,ddl]
    fmts={6:PCT6,7:PCT6,8:INT,9:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,17,1,"整改触发名单=交付等级C或D的供应商；责任岗位与时限按等级矩阵执行。",)
ws.cell(17,1).font=NF; ws.merge_cells("A17:L17")
autowidth(ws,[10,26,10,10,10,13,13,10,10,72,20,22]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- Sheet7 统计与核验 ----------
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("PO总数",(f"=COUNTA({TR}!A4:A{PO_LAST})",N_PO),"12家供应商×186张PO"),
 ("考核PO数",(f'=COUNTIF({S_},"考核")',N_ASSESS),"已闭环无剔除"),
 ("在途PO数",(f'=COUNTIF({S_},"在途")',N_TRANSIT),"未到货闭环"),
 ("剔除PO数",(f'=COUNTIF({S_},"剔除")',N_EXCL),"剔除原因非空"),
 ("取消PO数",(f'=COUNTIF({S_},"取消")',N_CANCEL),"全额取消"),
 ("口径合计",("=B5+B6+B7+B8",N_PO),"考核+在途+剔除+取消=186"),
 ("供应商判定行数",("=COUNTA('供应商交付指标'!A4:A15)",12),"12家全覆盖"),
 ("迟到PO清单行数",(f"=COUNTA('迟到PO清单'!A4:A{3+LT_N})",LT_N),"迟到清单实数"),
 ("供应商迟到PO合计",("=SUM('供应商交付指标'!T4:T15)",LT_N),"清单=汇总"),
 ("等级A数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"A")',GRADE_CNT["A"]),"等级分布"),
 ("等级B数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"B")',GRADE_CNT["B"]),"等级分布"),
 ("等级C数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"C")',GRADE_CNT["C"]),"等级分布"),
 ("等级D数",(f'=COUNTIF({SI}!$AB$4:$AB$15,"D")',GRADE_CNT["D"]),"等级分布"),
 ("等级合计",("=SUM(B13:B16)",12),"A+B+C+D=12"),
 ("整改触发数",(f'=COUNTIF({SI}!$AC$4:$AC$15,"触发")',TRIG_CNT["触发"]),"等级C或D"),
 ("数量勾稽差",(f"=ROUND(SUM({R_})-SUM({H_})-SUM({J_})-SUM({Y_})-SUM({Z_}),0)",0),"有效订购=收货+在途+扣减+余量，差=0"),
 ("验收扣减最小值",(f"=MIN({Y_})",min(p["reject"] for p in POS)),"须≥0"),
 ("未交付余量最小值",(f"=MIN({Z_})",min(p["unfilled"] for p in POS)),"须≥0"),
 ("分批PO合计",(f'=COUNTIFS({S_},"考核",{O_},1)',len(SPLIT_ROWS)),"分批交付标记=1"),
]
for i,(name,(fml,exp),note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：每PO有效订购=收货+在途+验收扣减+未交付余量；分项合计=合计，差异=0。",
 "在途口径PO不进入考核分母；剔除口径PO不进入考核与在途统计；取消PO不进入任何指标。",
 "考核窗口=要求到货日2026-10-01至2026-12-31；报告基准日2027-01-10，全部PO状态已定案。",
 "准时发货率-数量按发货数量加权；订单满足率分母为有效订购（订购-取消）。"]
for k,n in enumerate(notes,25):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,64]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"供应商交付指标核算报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "q4_window":[Q4_START.isoformat(),Q4_END.isoformat()],
 "pos":N_PO,"suppliers":len(SUPPLIERS),"categories":CATS,
 "states":{"考核":N_ASSESS,"在途":N_TRANSIT,"剔除":N_EXCL,"取消":N_CANCEL},
 "pool":{k:(float(v) if isinstance(v,float) else v) for k,v in POOL.items()},
 "split_pool":{k:(float(v) if isinstance(v,float) else v) for k,v in POOL_SPLIT.items()},
 "nonsplit_pool":{k:(float(v) if isinstance(v,float) else v) for k,v in POOL_NSPLIT.items()},
 "split_impact":{"split_ot_rate":float(POOL_SPLIT["ot_rate_cnt"]),"nonsplit_ot_rate":float(POOL_NSPLIT["ot_rate_cnt"]),
                 "diff":float(POOL_SPLIT["ot_rate_cnt"]-POOL_NSPLIT["ot_rate_cnt"]),
                 "split_n":POOL_SPLIT["n"],"nonsplit_n":POOL_NSPLIT["n"]},
 "grades":{k:GRADE_CNT[k] for k in ["A","B","C","D"]},
 "triggers":{k:TRIG_CNT[k] for k in ["触发","不触发"]},
 "late_po_count":LT_N,
 "per_supplier":[{"id":s[0],"name":s[1],"cat":s[2],"n_po":s[3],
   "assess":SUP_MET[s[0]]["n_assess"],"ot_cnt":SUP_MET[s[0]]["ot_cnt"],
   "ot_rate_cnt":float(SUP_MET[s[0]]["ot_rate_cnt"]),"ot_rate_qty":float(SUP_MET[s[0]]["ot_rate_qty"]),
   "eff_total":SUP_MET[s[0]]["eff_total"],"recv_total":SUP_MET[s[0]]["recv_total"],
   "fill_qty":float(SUP_MET[s[0]]["fill_qty"]),"fill_cnt":float(SUP_MET[s[0]]["fill_cnt"]),
   "ship_delay_total":SUP_MET[s[0]]["ship_delay_total"],"arr_delay_total":SUP_MET[s[0]]["arr_delay_total"],
   "late_cnt":SUP_MET[s[0]]["late_cnt"],"avg_arr_delay":float(SUP_MET[s[0]]["avg_arr_delay"]),
   "split_cnt":SUP_MET[s[0]]["split_cnt"],"transit_cnt":SUP_MET[s[0]]["transit_cnt"],
   "transit_qty":SUP_MET[s[0]]["transit_qty"],"overdue_days_total":SUP_MET[s[0]]["overdue_days_total"],
   "reject_total":SUP_MET[s[0]]["reject_total"],"unfilled_total":SUP_MET[s[0]]["unfilled_total"],
   "grade":SUP_MET[s[0]]["grade"],"trigger":SUP_MET[s[0]]["trigger"],
   "suggestion":suggest(s[0],SUP_MET[s[0]])} for s in SUPPLIERS],
 "thresholds":{"ot_d":OT_D,"ot_c":OT_C,"ot_a":OT_A,"fill_d":FILL_D,"fill_c":FILL_C,"fill_a":FILL_A,
   "late_d":LATE_D,"late_c":LATE_C,"late_a":LATE_A,"tr_d":TR_D,"tr_c":TR_C},
 "attachments":["附件01_交付指标核算任务书与口径规则.xlsx","附件02_供应商与品类主数据台账.xlsx",
   "附件03_Q4_PO交付明细台账.xlsx","附件04_供应商确认与剔除审批记录.xlsx","附件05_交付分级与整改触发规则矩阵.xlsx"],
 "deliverable":"供应商交付指标核算报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- 禁词自检（含xlsx内部XML） ----------
BANNED = ["朵"+"芽","Doo"+"ya","doo"+"ya","乐购"+"优品"]
hits=[]
for dp,_,fns in os.walk(PKG):
    if "attempt_input" in dp: continue
    for fn in fns:
        fp=os.path.join(dp,fn)
        try:
            if fn.endswith(".xlsx"):
                with zipfile.ZipFile(fp) as z:
                    for n in z.namelist():
                        if n.endswith(".xml") or n.endswith(".rels"):
                            txt=z.read(n).decode("utf-8","ignore")
                            for b in BANNED:
                                if b in txt: hits.append((fp,n,b))
            else:
                txt=open(fp,encoding="utf-8",errors="ignore").read()
                for b in BANNED:
                    if b in txt: hits.append((fp,"-",b))
        except Exception as e:
            hits.append((fp,"ERR",str(e)))
assert not hits, hits[:10]
print("banned-token scan clean")
