#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488170241828 商品损耗原因调查（零售损耗与防损工作流·组三）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037488170241828"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_START, PERIOD_END = date(2026, 7, 3), date(2026, 9, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1
REPORT_DATE = date(2026, 10, 31)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 经营单元：id -> (名称, 类型, 期间销售/出库额)
UNITS = {
 "S01": ("棉朵BloomBaby徐汇店","门店",D("4800000")),
 "S02": ("棉朵BloomBaby浦东店","门店",D("3600000")),
 "S03": ("棉朵BloomBaby杭州西湖店","门店",D("3000000")),
 "S04": ("棉朵BloomBaby南京新街口店","门店",D("2400000")),
 "S05": ("棉朵BloomBaby苏州园区店","门店",D("2000000")),
 "W01": ("棉朵BloomBaby上海青浦仓","仓库",D("12000000")),
 "W02": ("棉朵BloomBaby杭州余杭仓","仓库",D("9000000")),
}
CATS = ["奶粉与辅食","纸尿裤与湿巾","喂养用品","洗护用品","服饰鞋帽","玩具与益智"]
TYPES = ["破损损耗","过期损耗","盘亏损耗","退货损耗","临期降价损耗"]
RC = {
 "RC1":"物流包装与运输破损",
 "RC2":"仓储温控与堆存管理",
 "RC3":"临期预警与下架滞后",
 "RC4":"门店盘点与库存同步缺失",
 "RC5":"退货验收与复核缺失",
 "RC6":"收银录入与系统差异",
}
RC_ORDER = ["RC1","RC2","RC3","RC4","RC5","RC6"]
RC_DEPT_DIR = {
 "RC1":("仓储运营部","包装强度分级、卸货双人复核、承运商索赔闭环"),
 "RC2":("仓储运营部","温控阈值告警、先进先出、堆存限高"),
 "RC3":("商品运营部","临期预警提前45天、滞销批次让利出清"),
 "RC4":("门店运营部","月度盘点+动态安全库存、差异48小时核销"),
 "RC5":("客服与售后部","退货48小时验收、不可再售即报损"),
 "RC6":("信息部","条码校验、日结差异自动预警"),
}
# 判定阈值（核验说明 B16:B21 数值单元格引用）
TH_STORE, TH_WH = D("0.008"), D("0.005")
TH_CAT_SHARE, TH_TYPE_SHARE = D("0.30"), D("0.40")
TH_LARGE, TH_PENDING_SHARE = D("8000"), D("0.15")

# 损耗事件台账：unit, date, cat, ltype, qty, unit_cost, reg_rc("待核实"=待核实登记)
EV = [
 ("S01","2026-07-06","奶粉与辅食","破损损耗",10,268.00,"RC1"),
 ("S01","2026-07-19","纸尿裤与湿巾","过期损耗",15,148.00,"RC3"),
 ("S01","2026-07-30","喂养用品","盘亏损耗",8,95.00,"RC4"),
 ("S01","2026-08-07","洗护用品","退货损耗",20,62.00,"RC5"),
 ("S01","2026-08-16","奶粉与辅食","过期损耗",25,295.00,"RC3"),
 ("S01","2026-08-23","服饰鞋帽","破损损耗",12,158.00,"RC1"),
 ("S01","2026-09-03","玩具与益智","盘亏损耗",6,185.00,"RC4"),
 ("S01","2026-09-12","纸尿裤与湿巾","过期损耗",18,152.00,"RC3"),
 ("S01","2026-09-20","奶粉与辅食","破损损耗",8,282.00,"RC1"),
 ("S01","2026-09-26","洗护用品","退货损耗",14,58.00,"RC5"),
 ("S01","2026-08-11","奶粉与辅食","过期损耗",40,310.00,"RC3"),
 ("S01","2026-08-29","奶粉与辅食","临期降价损耗",30,240.00,"待核实"),
 ("S01","2026-09-15","纸尿裤与湿巾","盘亏损耗",10,150.00,"待核实"),
 ("S02","2026-07-08","纸尿裤与湿巾","破损损耗",8,155.00,"RC1"),
 ("S02","2026-07-21","洗护用品","过期损耗",12,66.00,"RC3"),
 ("S02","2026-08-02","奶粉与辅食","退货损耗",15,245.00,"RC5"),
 ("S02","2026-08-13","玩具与益智","盘亏损耗",5,120.00,"RC6"),
 ("S02","2026-08-25","喂养用品","破损损耗",10,88.00,"RC2"),
 ("S02","2026-09-05","服饰鞋帽","过期损耗",20,135.00,"RC3"),
 ("S02","2026-09-14","纸尿裤与湿巾","退货损耗",9,142.00,"RC5"),
 ("S02","2026-09-22","奶粉与辅食","临期降价损耗",16,210.00,"RC3"),
 ("S02","2026-08-18","洗护用品","盘亏损耗",7,98.00,"待核实"),
 ("S02","2026-09-08","玩具与益智","破损损耗",4,175.00,"待核实"),
 ("S03","2026-07-10","喂养用品","过期损耗",18,92.00,"RC3"),
 ("S03","2026-07-25","服饰鞋帽","破损损耗",14,118.00,"RC1"),
 ("S03","2026-08-05","奶粉与辅食","盘亏损耗",9,268.00,"RC4"),
 ("S03","2026-08-15","玩具与益智","退货损耗",12,78.00,"RC5"),
 ("S03","2026-08-27","奶粉与辅食","临期降价损耗",22,165.00,"RC3"),
 ("S03","2026-09-06","洗护用品","过期损耗",16,58.00,"RC3"),
 ("S03","2026-09-17","奶粉与辅食","破损损耗",11,245.00,"RC1"),
 ("S03","2026-09-24","喂养用品","盘亏损耗",7,105.00,"RC6"),
 ("S03","2026-08-08","服饰鞋帽","退货损耗",8,132.00,"待核实"),
 ("S03","2026-09-11","纸尿裤与湿巾","过期损耗",14,74.00,"待核实"),
 ("S04","2026-07-12","洗护用品","破损损耗",6,72.00,"RC1"),
 ("S04","2026-07-27","玩具与益智","盘亏损耗",4,88.00,"RC4"),
 ("S04","2026-08-08","纸尿裤与湿巾","过期损耗",10,54.00,"RC3"),
 ("S04","2026-08-20","服饰鞋帽","退货损耗",8,118.00,"RC5"),
 ("S04","2026-09-01","奶粉与辅食","临期降价损耗",12,140.00,"RC3"),
 ("S04","2026-09-05","纸尿裤与湿巾","破损损耗",9,128.00,"RC1"),
 ("S04","2026-09-15","喂养用品","破损损耗",7,95.00,"RC2"),
 ("S04","2026-09-26","洗护用品","盘亏损耗",5,76.00,"RC6"),
 ("S04","2026-08-24","服饰鞋帽","盘亏损耗",6,92.00,"待核实"),
 ("S04","2026-08-30","奶粉与辅食","过期损耗",9,49.00,"待核实"),
 ("S05","2026-07-15","服饰鞋帽","过期损耗",14,48.00,"RC3"),
 ("S05","2026-07-29","奶粉与辅食","退货损耗",10,156.00,"RC5"),
 ("S05","2026-08-10","玩具与益智","破损损耗",8,84.00,"RC1"),
 ("S05","2026-08-22","喂养用品","盘亏损耗",6,72.00,"RC4"),
 ("S05","2026-09-03","洗护用品","临期降价损耗",9,118.00,"RC3"),
 ("S05","2026-09-18","纸尿裤与湿巾","过期损耗",11,52.00,"RC3"),
 ("S05","2026-09-27","奶粉与辅食","盘亏损耗",4,68.00,"RC6"),
 ("S05","2026-09-08","喂养用品","破损损耗",5,148.00,"待核实"),
 ("S05","2026-08-05","玩具与益智","退货损耗",7,134.00,"待核实"),
 ("W01","2026-07-04","奶粉与辅食","破损损耗",120,245.00,"RC1"),
 ("W01","2026-07-17","纸尿裤与湿巾","破损损耗",60,152.00,"RC1"),
 ("W01","2026-07-31","奶粉与辅食","过期损耗",45,288.00,"RC3"),
 ("W01","2026-08-13","喂养用品","盘亏损耗",25,96.00,"RC4"),
 ("W01","2026-08-26","洗护用品","过期损耗",30,64.00,"RC3"),
 ("W01","2026-09-08","服饰鞋帽","破损损耗",40,178.00,"RC1"),
 ("W01","2026-09-19","玩具与益智","盘亏损耗",18,110.00,"RC6"),
 ("W01","2026-09-29","纸尿裤与湿巾","退货损耗",22,138.00,"RC5"),
 ("W01","2026-08-07","奶粉与辅食","破损损耗",80,232.00,"待核实"),
 ("W01","2026-09-12","喂养用品","过期损耗",15,76.00,"待核实"),
 ("W02","2026-07-09","纸尿裤与湿巾","破损损耗",50,162.00,"RC1"),
 ("W02","2026-07-23","洗护用品","过期损耗",35,58.00,"RC3"),
 ("W02","2026-08-06","玩具与益智","盘亏损耗",20,84.00,"RC4"),
 ("W02","2026-08-19","奶粉与辅食","退货损耗",18,172.00,"RC5"),
 ("W02","2026-09-01","服饰鞋帽","过期损耗",28,132.00,"RC3"),
 ("W02","2026-09-15","喂养用品","破损损耗",35,96.00,"RC2"),
 ("W02","2026-09-26","洗护用品","盘亏损耗",12,74.00,"RC6"),
 ("W02","2026-09-21","纸尿裤与湿巾","退货损耗",15,128.00,"待核实"),
 ("W02","2026-08-11","服饰鞋帽","破损损耗",30,158.00,"待核实"),
]

# 待核实记录复核底稿（附件04）：event_id -> (证据摘要, 证据完整度, 责任确认, 差异说明, 复核归因建议, 复核日期, 复核人)
# 复核结论由规则推导：差异说明非空→非损耗；否则完整且确认→确认损耗；否则继续核实
REVIEW = {
 "L-012": ("临期批次清仓记录+收银让利流水+效期标签照片三方一致","完整","是","","RC3","2026-10-08","损耗复核专员-林澈"),
 "L-013": ("与8月门店盘点差异重复登记，系统比对为同一笔差异","完整","是","重复登记","—","2026-10-09","门店复核-苏叶"),
 "L-022": ("盘点表与POS流水核对一致，货架缺货属实","完整","是","","RC4","2026-10-10","损耗复核专员-林澈"),
 "L-023": ("仅有口头报告，缺破损照片与出入库单","不完整","否","","—","2026-10-12","门店复核-苏叶"),
 "L-032": ("退货签收单+二次上架检查记录齐全，确认不可再售","完整","是","","RC5","2026-10-13","仓储复核-陈默"),
 "L-033": ("效期台账显示批次仍在保质期内，系上架日期录入差错","不完整","否","录入差错","—","2026-10-14","门店复核-苏叶"),
 "L-042": ("月度盘点差异单+调拨记录核对一致","完整","是","","RC4","2026-10-15","门店复核-苏叶"),
 "L-043": ("效期标签照片缺失，责任人未确认报损原因","完整","否","","—","2026-10-16","损耗复核专员-林澈"),
 "L-051": ("到货验收单+破损影像+供应商理赔回执一致","完整","是","","RC2","2026-10-17","仓储复核-陈默"),
 "L-052": ("退货商品已完成二次销售，登记金额系重复计算","完整","是","录入差错","—","2026-10-18","门店复核-苏叶"),
 "L-061": ("整托破损影像+承运方事故单+复盘记录完整","完整","是","","RC1","2026-10-19","仓储复核-陈默"),
 "L-062": ("效期台账与实物抽查不一致，责任部门未确认","不完整","否","","—","2026-10-20","仓储复核-陈默"),
 "L-070": ("退货质检单+处置记录齐全，确认不可再售","完整","是","","RC5","2026-10-21","仓储复核-陈默"),
 "L-071": ("与L-068配送破损批次重复登记，系统比对为同一批次","不完整","否","重复登记","—","2026-10-22","仓储复核-陈默"),
}
REVIEW_ORDER = ["确认损耗","非损耗","继续核实"]

def review_outcome(rec):
    _ev,_comp,_conf,diff,_rc,_d,_r = rec
    if diff: return "非损耗"
    if _comp == "完整" and _conf == "是": return "确认损耗"
    return "继续核实"

# 台账备注：类型基础备注 + 重点事件覆盖
REMARK_BASE = {"破损损耗":"破损登记","过期损耗":"效期台账登记","盘亏损耗":"盘点差异登记",
               "退货损耗":"退货处置登记","临期降价损耗":"临期让利登记"}
REMARK_OVERRIDE = {
 "L-011":"奶粉整批效期临界，清仓让利处理","L-013":"疑似与盘点差异重复登记","L-023":"破损仅有口头报告",
 "L-033":"效期台账与实物不符","L-043":"效期标签照片缺失","L-052":"退货商品已二次销售",
 "L-053":"整托运输破损","L-061":"整托运输破损，承运方事故","L-062":"效期台账与实物抽查不一致",
 "L-070":"退货质检后不可再售","L-071":"与配送破损批次重复登记",
}

EVENTS = []
for i, row in enumerate(EV, 1):
    unit, day, cat, ltype, qty, cost, rc = row
    eid = f"L-{i:03d}"
    amt = money(D(qty) * D(str(cost)))
    status = "待核实" if rc == "待核实" else "已确认"
    if status == "待核实":
        assert eid in REVIEW, f"missing review for {eid}"
        outcome = review_outcome(REVIEW[eid])
        rec = REVIEW[eid]
        final_rc = rec[4] if outcome == "确认损耗" else ("待核实未归因" if outcome == "继续核实" else "不适用（非损耗）")
        review_col = outcome
    else:
        outcome, final_rc, review_col = None, rc, "不适用"
        rec = None
    counted = amt if (status == "已确认" or outcome == "确认损耗") else D("0")
    remark = REMARK_OVERRIDE.get(eid, REMARK_BASE[ltype])
    EVENTS.append(dict(id=eid, unit=unit, date=dt(day), cat=cat, ltype=ltype, qty=qty,
                       cost=D(str(cost)), amt=amt, status=status, reg_rc=rc,
                       review=review_col, final_rc=final_rc, counted=counted,
                       review_rec=rec, remark=remark))

assert len(EVENTS) == 71
assert sum(1 for e in EVENTS if e["status"] == "已确认") == 57
assert sum(1 for e in EVENTS if e["status"] == "待核实") == 14
assert set(e["id"] for e in EVENTS if e["status"] == "待核实") == set(REVIEW)

REG_TOTAL = sum(e["amt"] for e in EVENTS)
CNT_TOTAL = sum(e["counted"] for e in EVENTS)
PEND_EVENTS = [e for e in EVENTS if e["status"] == "待核实"]
PEND_REG = sum(e["amt"] for e in PEND_EVENTS)
PEND_CNT = sum(e["counted"] for e in PEND_EVENTS)
PEND_OUT = {k: sum(1 for e in PEND_EVENTS if e["review"] == k) for k in REVIEW_ORDER}
assert (len(EVENTS), PEND_OUT["确认损耗"], PEND_OUT["非损耗"], PEND_OUT["继续核实"]) == (71, 7, 4, 3)
assert REG_TOTAL == D("208036.00") and CNT_TOTAL == D("197541.00")
assert PEND_REG == D("41209.00") and PEND_CNT == D("30714.00")
assert round(float(PEND_REG / REG_TOTAL), 6) == 0.198086

# ---- 汇总闭合 ----
def zero(): return Decimal("0")
unit_loss = defaultdict(zero); unit_ev = defaultdict(int); unit_reg = defaultdict(zero)
type_loss = defaultdict(zero); type_cnt = defaultdict(int)
cat_loss = defaultdict(zero); cat_cnt = defaultdict(int)
rc_loss = defaultdict(zero); rc_cnt = defaultdict(int)
for e in EVENTS:
    unit_loss[e["unit"]] += e["counted"]; unit_ev[e["unit"]] += 1; unit_reg[e["unit"]] += e["amt"]
    if e["counted"] > 0:
        type_loss[e["ltype"]] += e["counted"]; type_cnt[e["ltype"]] += 1
        cat_loss[e["cat"]] += e["counted"]; cat_cnt[e["cat"]] += 1
        if e["final_rc"].startswith("RC"):
            rc_loss[e["final_rc"]] += e["counted"]; rc_cnt[e["final_rc"]] += 1
UNIT_LOSS = {u: unit_loss[u] for u in UNITS}
assert sum(UNIT_LOSS.values()) == CNT_TOTAL
assert sum(type_loss.values()) == sum(cat_loss.values()) == sum(rc_loss.values()) == CNT_TOTAL
assert sum(type_cnt.values()) == sum(cat_cnt.values()) == sum(rc_cnt.values()) == 64
BASE_TOTAL = sum(u[2] for u in UNITS.values())
GRAND_RATE = CNT_TOTAL / BASE_TOTAL
LARGE_EVENTS = [e for e in EVENTS if e["counted"] >= TH_LARGE]
UNIT_RATE = {u: UNIT_LOSS[u] / UNITS[u][2] for u in UNITS}
UNIT_THR = {u: (TH_STORE if UNITS[u][1] == "门店" else TH_WH) for u in UNITS}
UNIT_ABN = {u: UNIT_RATE[u] > UNIT_THR[u] for u in UNITS}
assert UNIT_ABN == {"S01": True, "S02": False, "S03": False, "S04": False, "S05": False, "W01": True, "W02": False}
assert sum(1 for u in UNITS if UNIT_ABN[u]) == 2
TYPE_SHARE = {t: type_loss[t] / CNT_TOTAL for t in TYPES}
CAT_SHARE = {c: cat_loss[c] / CNT_TOTAL for c in CATS}
RC_SHARE = {r: rc_loss[r] / CNT_TOTAL for r in RC_ORDER}
assert len(LARGE_EVENTS) == 6
assert CAT_SHARE["奶粉与辅食"] > TH_CAT_SHARE and TYPE_SHARE["破损损耗"] > TH_TYPE_SHARE
assert PEND_REG / REG_TOTAL > TH_PENDING_SHARE
print("data ok:", len(EVENTS), "events; counted", CNT_TOTAL, "rate", pct6(GRAND_RATE))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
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
def _crit_match(value,criteria):
    if isinstance(criteria,str):
        for op in (">=","<=",">","<","<>","="):
            if criteria.startswith(op):
                try: rhs=float(criteria[len(op):])
                except ValueError: return value==criteria
                if value is None or isinstance(value,str): return False
                v=float(value)
                return {">=":v>=rhs,"<=":v<=rhs,">":v>rhs,"<":v<rhs,"<>":v!=rhs,"=":v==rhs}[op]
        return value==criteria
    return value==criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if _crit_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if _crit_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    return None  # Excel IF短路分支在验证器中急求值，未命中返回None由EXPECT断言兜底
def xindex(rng,*args):
    if isinstance(rng,XRange):
        row=int(args[0]) if args else 1; col=int(args[1]) if len(args)>1 else 1
        return rng.rows[row-1][col-1]
    return rng
def xmatch(key,rng,match_type=0):
    vals=flatten(rng)
    if match_type==0:
        for i,v in enumerate(vals):
            if v==key: return i+1
        raise ValueError(f"MATCH missing key: {key!r}")
    raise ValueError("MATCH only supports exact match")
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
         'ABS':abs,'VLOOKUP':xvlookup,'INDEX':xindex,'MATCH':xmatch,'LEN':lambda value: len(excel_text(value))}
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
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"损耗调查任务书",f"{ENTITY} · 商品损耗原因调查任务书",["项目","内容"],[
 ["核查主体",f"{COMPANY}（品牌：{ENTITY}，母婴快消）"],["统计期间",f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}，共{PERIOD_DAYS}天"],
 ["覆盖单元","5家门店+2个仓配中心=7个经营单元"],["事件规模","损耗事件台账71条登记记录，其中待核实14条"],
 ["输出","《商品损耗原因调查报告.xlsx》"],["报告基准日","2026-10-31"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"损耗分类与计价",f"{ENTITY} · 损耗分类与计价口径",["损耗类型","定义","计价口径"],[
 ["破损损耗","运输、仓储堆存或作业造成的实物破损、变形、封箱损坏","按登记数量×进货单位成本计价"],
 ["过期损耗","超过保质期或效期管理失效导致的报废","按登记数量×进货单位成本计价"],
 ["盘亏损耗","盘点实盘少于账面库存的差异损失","按登记数量×进货单位成本计价"],
 ["退货损耗","退货商品验收后无法二次销售的处置损失","按登记数量×进货单位成本计价"],
 ["临期降价损耗","临期商品让利出清产生的价差损失","按登记数量×计价差额计价"],
 ["计入规则","已确认登记全部计入；待核实记录按附件04复核结论计入","计入损耗金额=登记损耗金额×计入标记"],
 ["金额精度","全部金额用Decimal与ROUND_HALF_UP保留2位小数","禁止四舍五入到元"]],[18,44,64])
sheet_table(wb,"阈值与复核口径",f"{ENTITY} · 异常阈值与待核实复核口径",["规则","阈值/口径","适用范围"],[
 ["单元损耗率","门店>0.800000%、仓库>0.500000%判定异常","损耗率=计入损耗金额/期间销售或出库额"],
 ["品类损耗占比",">30.000000%判定结构异常","占比=品类计入金额/计入损耗总额"],
 ["损耗类型占比",">40.000000%判定结构异常","占比=类型计入金额/计入损耗总额"],
 ["单笔大额复核","单笔计入损耗金额≥8000.00元列入复核清单","全部计入事件"],
 ["待核实登记占比",">15.000000%判定核实积压风险","待核实登记金额/全部登记金额"],
 ["待核实复核","差异说明非空→非损耗；证据完整且责任确认→确认损耗；否则继续核实","14条待核实记录逐条复核"],
 ["根因归因","确认损耗按复核归因建议归入RC1~RC6；继续核实暂不归因","计入损耗事件逐条归因"]
],[22,72,48])
wb.save(os.path.join(ATT,"附件01_损耗调查任务书与口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"损耗事件台账",f"{ENTITY} · {PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}损耗事件台账",
 ["事件ID","损耗日期","单元ID","单元名称","单元类型","商品品类","损耗类型","数量","单位成本（元）","登记损耗金额（元）","登记状态","登记根因","备注"],
 [[e["id"],e["date"],e["unit"],UNITS[e["unit"]][0],UNITS[e["unit"]][1],e["cat"],e["ltype"],e["qty"],float(e["cost"]),float(e["amt"]),e["status"],e["reg_rc"],e["remark"]] for e in EVENTS],
 [12,13,10,26,10,14,14,8,14,16,10,10,40],
 {2:"yyyy-mm-dd",9:NUM2,10:NUM2},
 [f"统计期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天；登记状态为待核实的记录须按附件04复核底稿逐条复核后再计入。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 损耗台账字段口径",["字段","说明"],[
 ["损耗日期","损耗发生或登记确认日期，均在统计期内"],["单元类型","门店按期间销售额、仓库按期间出库额作为损耗率分母"],
 ["数量","损耗商品件数/箱数，按库存单位计"],["单位成本","进货单位成本（元），不含税"],
 ["登记损耗金额","数量×单位成本，已按Decimal+ROUND_HALF_UP保留2位"],["登记状态","已确认=直接计入；待核实=须复核后按结论计入或剔除"],
 ["登记根因","登记环节的初步归因；待核实记录统一登记为待核实"],["备注","登记备注，重点事件有专项说明"]],[18,108])
wb.save(os.path.join(ATT,"附件02_门店仓储损耗事件台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"经营单元基数",f"{ENTITY} · 经营单元期间基数与阈值",["单元ID","单元名称","单元类型","统计期间","期间销售/出库额（元）","损耗率阈值","阈值口径"],
 [[u,UNITS[u][0],UNITS[u][1],f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",float(UNITS[u][2]),float(TH_STORE if UNITS[u][1]=="门店" else TH_WH),"损耗率=计入损耗金额/期间销售或出库额"] for u in UNITS],
 [10,30,10,24,20,12,56],{5:NUM2,6:PCT6},
 ["门店以期间销售额（不含税）为分母，仓库以期间出库额（不含税）为分母；损耗率保留6位小数。"])
sheet_table(wb,"商品品类目录",f"{ENTITY} · 商品品类目录",["商品品类","典型商品","计价说明","损耗关注点"],[
 ["奶粉与辅食","婴幼儿配方奶、米粉、果泥、吸吸餐","高客单价，效期与破损敏感","效期批次管理、运输包装"],
 ["纸尿裤与湿巾","纸尿裤、拉拉裤、湿巾、大包装抽纸","周转快，破损与丢失并存","仓储堆存、收银录入"],
 ["喂养用品","奶瓶、奶嘴、辅食碗、吸管杯","易碎件占比高","到货验收、陈列规范"],
 ["洗护用品","婴儿沐浴、护肤、洗衣液","保质期长，退货率波动","退货复核、临期管理"],
 ["服饰鞋帽","婴童服装、鞋袜、帽子","季节性强，退货率高","退货验收、二次上架"],
 ["玩具与益智","早教玩具、绘本、积木","小件易丢，盘亏占比高","盘点流程、货架管理"]],[16,30,40,44])
wb.save(os.path.join(ATT,"附件03_商品品类与经营基数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
pend=[e for e in EVENTS if e["status"]=="待核实"]
sheet_table(wb,"待核实记录复核底稿",f"{ENTITY} · {len(pend)}条待核实损耗记录复核底稿",
 ["事件ID","单元ID","单元名称","商品品类","损耗类型","登记损耗金额（元）","复核证据摘要","证据完整度","责任部门确认","差异说明","复核归因建议","复核日期","复核人"],
 [[e["id"],e["unit"],UNITS[e["unit"]][0],e["cat"],e["ltype"],float(e["amt"])]+list(e["review_rec"][:7]) for e in pend],
 [12,10,26,14,14,16,52,10,12,12,14,12,20],{6:NUM2,12:"yyyy-mm-dd"},
 ["复核结论按口径推导：差异说明非空→非损耗（剔除）；证据完整度=完整且责任部门确认=是→确认损耗（计入，按复核归因建议归因）；其余→继续核实（暂不计入，继续追查）。"])
sheet_table(wb,"复核口径说明",f"{ENTITY} · 待核实复核口径",["项目","口径"],[
 ["复核范围","登记状态=待核实的14条损耗事件，逐条给出证据与差异说明"],
 ["确认损耗","证据完整且责任部门确认且无差异说明，计入损耗并按复核归因建议归因"],
 ["非损耗","存在重复登记或录入差错等差异说明，登记金额全额剔除"],
 ["继续核实","证据不完整或责任部门未确认且无差异说明，暂不计入损耗，列入后续追查"],
 ["金额口径","复核只改变计入标记，不改变登记损耗金额本身；计入金额=登记金额×计入标记"],
 ["复核日期","均在统计期结束后、报告基准日2026-10-31前完成"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[20,100])
wb.save(os.path.join(ATT,"附件04_待核实损耗记录.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
RC_MATRIX = {
 "RC1":("破损损耗","到货验收单、破损影像、承运方事故单"),
 "RC2":("破损损耗、过期损耗","温控记录、堆存巡检表、效期台账"),
 "RC3":("过期损耗、临期降价损耗","效期标签、临期清单、让利流水"),
 "RC4":("盘亏损耗","盘点差异单、POS流水、调拨记录"),
 "RC5":("退货损耗","退货签收单、二次上架检查、质检记录"),
 "RC6":("盘亏损耗","POS流水、录入日志、差异说明"),
}
sheet_table(wb,"根因证据矩阵",f"{ENTITY} · 损耗根因归因矩阵",["根因ID","根因名称","涉及损耗类型","典型证据","责任部门","整改方向"],
 [[rid,RC[rid],RC_MATRIX[rid][0],RC_MATRIX[rid][1],RC_DEPT_DIR[rid][0],RC_DEPT_DIR[rid][1]] for rid in RC_ORDER]
 ,[10,26,20,44,16,52])
sheet_table(wb,"异常阈值矩阵",f"{ENTITY} · 异常阈值判定矩阵",["规则ID","阈值规则","阈值","适用范围","超标处理"],[
 ["T1","单元损耗率","门店>0.800000%、仓库>0.500000%","7个经营单元","列入整改队列，限期降至阈值内"],
 ["T2","品类损耗占比",">30.000000%","6个商品品类","启动品类专项排查"],
 ["T3","损耗类型占比",">40.000000%","5类损耗类型","启动类型专项防控"],
 ["T4","单笔大额损耗","计入金额≥8000.00元","全部计入事件","逐笔复核并留痕"],
 ["T5","待核实登记占比",">15.000000%","14条待核实记录","核实积压预警，限期清零"]
],[8,18,44,22,40])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["事件总数","已确认登记+待核实登记","两类登记状态合计=台账行数"],["复核结论","确认损耗+非损耗+继续核实","三类复核结论合计=待核实记录数"],
 ["计入口径","已确认登记+复核确认损耗计入；非损耗与继续核实不计入","计入事件数=已确认数+确认损耗数"],
 ["金额勾稽","分项汇总=合计","单元/类型/品类/根因四维金额合计=计入损耗总额，勾稽差=0"],
 ["占比勾稽","各维度占比合计","类型/品类/根因占比合计=100.000000%"],
 ["损耗率","计入损耗金额/期间销售或出库额","保留6位小数"]
],[20,60,48])
wb.save(os.path.join(ATT,"附件05_根因证据与异常阈值矩阵.xlsx"))

# ---------- deliverable ----------
SNAP = "'事件台账快照'"
OV = "'损耗调查总览'"
ST = "'损耗结构分析'"
UT = "'单元损耗率核算'"
GY = "'复核归类明细'"
JL = "'调查说明'"

# Sheet 1: 损耗调查总览
wb=openpyxl.Workbook(); ws=wb.active; ws.title="损耗调查总览"
ws.cell(1,1,f"{ENTITY} · 商品损耗原因调查报告").font=TF; ws.merge_cells("A1:D1")
for row,label,val,fmt in [
 (3,"统计期间","2026-07-03至2026-09-30",None),(4,"报告基准日",to_excel(REPORT_DATE),"yyyy-mm-dd"),
 (5,"覆盖经营单元",7,INT),(6,"门店单元损耗率阈值",float(TH_STORE),PCT6),(7,"仓库单元损耗率阈值",float(TH_WH),PCT6),
 (8,"品类损耗占比阈值",float(TH_CAT_SHARE),PCT6),(9,"损耗类型占比阈值",float(TH_TYPE_SHARE),PCT6),
 (10,"单笔大额复核阈值",float(TH_LARGE),NUM2),(11,"待核实登记占比阈值",float(TH_PENDING_SHARE),PCT6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","指标","结果","依据"],1): put(ws,13,j,h,bold=True,fill=HDR)
metrics=[
 ("损耗事件归集","登记事件总数",f"=COUNTA({SNAP}!$A$4:$A$74)",71,INT,"损耗事件台账全量"),
 ("损耗事件归集","待核实登记数",f'=COUNTIF({SNAP}!$K$4:$K$74,"待核实")',14,INT,"附件02登记状态"),
 ("待核实记录归类","复核确认损耗",f'=COUNTIFS({SNAP}!$K$4:$K$74,"待核实",{SNAP}!$R$4:$R$74,"确认损耗")',7,INT,"附件04复核口径"),
 ("待核实记录归类","复核判定非损耗",f'=COUNTIFS({SNAP}!$K$4:$K$74,"待核实",{SNAP}!$R$4:$R$74,"非损耗")',4,INT,"差异说明非空剔除"),
 ("待核实记录归类","复核继续核实",f'=COUNTIFS({SNAP}!$K$4:$K$74,"待核实",{SNAP}!$R$4:$R$74,"继续核实")',3,INT,"证据不全暂不计入"),
 ("损耗率与占比核算","计入损耗事件数",f"=SUM({SNAP}!$T$4:$T$74)",64,INT,"已确认+确认损耗"),
 ("损耗率与占比核算","计入损耗金额合计",f"=SUM({SNAP}!$U$4:$U$74)",float(CNT_TOTAL),NUM2,"计入标记×登记金额"),
 ("损耗率与占比核算","综合损耗率",f"=SUM({SNAP}!$U$4:$U$74)/MAX(SUM({UT}!$D$4:$D$10),1)",float(GRAND_RATE),PCT6,"计入金额/期间销售出库额合计"),
 ("损耗率与占比核算","登记损耗金额合计",f"=SUM({SNAP}!$J$4:$J$74)",float(REG_TOTAL),NUM2,"全部登记口径"),
 ("异常阈值判定","异常经营单元数",f'=COUNTIF({UT}!$I$4:$I$10,"异常")',2,INT,"门店>0.8%/仓库>0.5%"),
 ("异常阈值判定","结构异常项数",f'=COUNTIF({ST}!$F$4:$F$8,"结构异常")+COUNTIF({ST}!$F$12:$F$17,"结构异常")',2,INT,"品类>30%/类型>40%"),
 ("异常阈值判定","单笔大额复核数",f"=COUNTIF({SNAP}!$V$4:$V$74,1)",6,INT,"计入金额≥8000元"),
 ("异常阈值判定","待核实登记占比",f'=SUMIFS({SNAP}!$J$4:$J$74,{SNAP}!$K$4:$K$74,"待核实")/MAX(SUM({SNAP}!$J$4:$J$74),1)',float(PEND_REG/REG_TOTAL),PCT6,"登记口径待核实/全部登记"),
 ("根因归因分析","金额最大根因",f"=INDEX({ST}!$A$21:$A$26,MATCH(MAX({ST}!$D$21:$D$26),{ST}!$D$21:$D$26,0))","RC1",None,"根因维度金额最高者"),
 ("根因归因分析","最大根因占比",f"=VLOOKUP(C27,{ST}!$A$21:$F$26,6,FALSE)",float(RC_SHARE["RC1"]),PCT6,"RC1计入金额占比"),
]
for i,(mod,ind,formula,cached,fmt,note) in enumerate(metrics,14):
    put(ws,i,1,mod); put(ws,i,2,ind); put(ws,i,3,(formula,cached),fmt=fmt); put(ws,i,4,note)
autowidth(ws,[16,20,14,52]); wrap_all(ws,1)
put(ws,30,1,"报告基准日2026-10-31；统计口径与判定阈值详见『调查说明』；平台能力选项数量/顺序以领取时为准。",)
ws.merge_cells("A30:D30"); ws.cell(30,1).font=NF

# Sheet 2: 事件台账快照（数据底表，71行）
ws=wb.create_sheet("事件台账快照")
sh=["事件ID","损耗日期","单元ID","单元名称","单元类型","商品品类","损耗类型","数量","单位成本（元）","登记损耗金额（元）","登记状态","登记根因","备注","复核差异说明","复核证据完整度","责任部门确认","复核归因建议","复核结论","归因根因","计入标记","计入金额（元）","大额复核标记"]
ws.cell(1,1,f"{ENTITY} · 损耗事件台账快照（71条，复核结论与计入标记为公式推导）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
fmts={2:"yyyy-mm-dd",9:NUM2,10:NUM2,20:INT,21:NUM2,22:INT}
for i,e in enumerate(EVENTS):
    r=i+4; rec=e["review_rec"]
    pend=e["status"]=="待核实"
    snap_S=e["final_rc"] if e["counted"]>0 else "不适用"
    vals=[e["id"],e["date"],e["unit"],UNITS[e["unit"]][0],UNITS[e["unit"]][1],e["cat"],e["ltype"],e["qty"],float(e["cost"]),
          (f"=ROUND(H{r}*I{r},2)",float(e["amt"])),e["status"],e["reg_rc"],e["remark"],
          (rec[3] or "—") if pend else "—",rec[1] if pend else "—",rec[2] if pend else "—",rec[4] if pend else "—",
          (f'=IF(K{r}="待核实",IF(N{r}<>"—","非损耗",IF(AND(O{r}="完整",P{r}="是"),"确认损耗","继续核实")),"不适用")',e["review"]),
          (f'=IF(T{r}=1,IF(K{r}="待核实",Q{r},L{r}),"不适用")',snap_S),
          (f'=IF(K{r}="待核实",IF(R{r}="确认损耗",1,0),1)',1 if e["counted"]>0 else 0),
          (f"=IF(T{r}=1,J{r},0)",float(e["counted"])),
          (f"=IF(U{r}>={OV}!$B$10,1,0)",1 if e["counted"]>=TH_LARGE else 0)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,76,1,"台账闭合：71条=57已确认+14待核实；计入64条=57已确认+7确认损耗；计入金额合计=197541.00元",)
ws.merge_cells("A76:V76"); ws.cell(76,1).font=NF
autowidth(ws,[10,12,9,24,9,13,12,7,12,14,10,9,26,14,12,10,10,10,9,9,14,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 3: 待核实复核归类明细（14条，全部VLOOKUP自快照）
ws=wb.create_sheet("复核归类明细")
gh=["事件ID","单元名称","商品品类","损耗类型","登记损耗金额（元）","复核证据摘要","证据完整度","责任部门确认","差异说明","复核归因建议","复核结论","计入损耗金额（元）","归因根因","归因根因名称"]
ws.cell(1,1,f"{ENTITY} · {len(PEND_EVENTS)}条待核实损耗记录复核归类明细").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
RNG=f"{SNAP}!$A$4:$V$74"
for i,e in enumerate(PEND_EVENTS):
    r=i+4; rec=e["review_rec"]
    rc_name=RC[e["final_rc"]] if e["counted"]>0 else "—"
    vals=[e["id"],
      (f"=VLOOKUP(A{r},{RNG},4,FALSE)",UNITS[e["unit"]][0]),
      (f"=VLOOKUP(A{r},{RNG},6,FALSE)",e["cat"]),
      (f"=VLOOKUP(A{r},{RNG},7,FALSE)",e["ltype"]),
      (f"=VLOOKUP(A{r},{RNG},10,FALSE)",float(e["amt"])),
      rec[0],
      (f"=VLOOKUP(A{r},{RNG},15,FALSE)",rec[1]),
      (f"=VLOOKUP(A{r},{RNG},16,FALSE)",rec[2]),
      (f"=VLOOKUP(A{r},{RNG},14,FALSE)",rec[3] or "—"),
      (f"=VLOOKUP(A{r},{RNG},17,FALSE)",rec[4]),
      (f"=VLOOKUP(A{r},{RNG},18,FALSE)",e["review"]),
      (f"=VLOOKUP(A{r},{RNG},21,FALSE)",float(e["counted"])),
      (f"=VLOOKUP(A{r},{RNG},19,FALSE)",e["final_rc"] if e["counted"]>0 else "不适用"),
      (f'=IF(M{r}="不适用","—",VLOOKUP(M{r},{JL}!$A$13:$D$18,2,FALSE))',rc_name)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (5,12) else None)
put(ws,19,1,"复核结论分布",bold=True)
put(ws,19,2,"确认损耗"); put(ws,19,3,(f'=COUNTIF(K4:K17,"确认损耗")',7),fmt=INT)
put(ws,19,4,"非损耗");     put(ws,19,5,(f'=COUNTIF(K4:K17,"非损耗")',4),fmt=INT)
put(ws,19,6,"继续核实");   put(ws,19,7,(f'=COUNTIF(K4:K17,"继续核实")',3),fmt=INT)
put(ws,19,8,"计入金额合计"); put(ws,19,9,(f"=SUM(L4:L17)",float(PEND_CNT)),fmt=NUM2,bold=True)
autowidth(ws,[10,22,13,12,14,44,10,10,12,10,10,14,9,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 4: 单元损耗率核算（7单元+基数阈值对照）
ws=wb.create_sheet("单元损耗率核算")
uh=["单元ID","单元名称","单元类型","期间销售/出库额（元）","计入损耗金额（元）","计入事件数","损耗率","损耗率阈值","阈值判定","整改提示"]
ws.cell(1,1,f"{ENTITY} · 7个经营单元损耗率核算（门店>0.800000%、仓库>0.500000%判异常）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(uh))
for j,h in enumerate(uh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
UCNT={u:sum(1 for e in EVENTS if e["unit"]==u and e["counted"]>0) for u in UNITS}
for i,u in enumerate(UNITS):
    r=i+4
    vals=[u,
      (f"=VLOOKUP(A{r},$A$15:$E$21,2,FALSE)",UNITS[u][0]),
      (f"=VLOOKUP(A{r},$A$15:$E$21,3,FALSE)",UNITS[u][1]),
      (f"=VLOOKUP(A{r},$A$15:$E$21,4,FALSE)",float(UNITS[u][2])),
      (f"=SUMIFS({SNAP}!$U$4:$U$74,{SNAP}!$C$4:$C$74,A{r})",float(UNIT_LOSS[u])),
      (f"=SUMIFS({SNAP}!$T$4:$T$74,{SNAP}!$C$4:$C$74,A{r})",UCNT[u]),
      (f"=E{r}/MAX(D{r},1)",float(UNIT_RATE[u])),
      (f"=VLOOKUP(A{r},$A$15:$E$21,5,FALSE)",float(UNIT_THR[u])),
      (f"=IF(G{r}>H{r},\"异常\",\"正常\")","异常" if UNIT_ABN[u] else "正常"),
      (f'=IF(I{r}="异常","损耗率超阈值，启动专项排查","—")',"损耗率超阈值，启动专项排查" if UNIT_ABN[u] else "—")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={4:NUM2,5:NUM2,6:INT,7:PCT6,8:PCT6}.get(j))
put(ws,11,1,"合计",bold=True)
for col,formula,cached,fmt in [("D","=SUM(D4:D10)",float(BASE_TOTAL),NUM2),("E","=SUM(E4:E10)",float(CNT_TOTAL),NUM2),
                               ("F","=SUM(F4:F10)",64,INT),("G","=E11/MAX(D11,1)",float(GRAND_RATE),PCT6)]:
    put(ws,11,ord(col)-64,(formula,cached),fmt=fmt,bold=True)
put(ws,13,1,"经营单元基数与阈值（数据来源：附件03）",bold=True); ws.merge_cells("A13:J13")
for j,h in enumerate(["单元ID","单元名称","单元类型","期间销售/出库额（元）","损耗率阈值"],1): put(ws,14,j,h,bold=True,fill=HDR)
for i,u in enumerate(UNITS):
    r=15+i
    put(ws,r,1,u); put(ws,r,2,UNITS[u][0]); put(ws,r,3,UNITS[u][1]); put(ws,r,4,float(UNITS[u][2]),fmt=NUM2)
    put(ws,r,5,(f'=IF(C{r}="门店",{OV}!$B$6,{OV}!$B$7)',float(UNIT_THR[u])),fmt=PCT6)
autowidth(ws,[9,24,9,18,16,11,11,12,10,26]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 5: 损耗结构分析（类型/品类/根因三维）
ws=wb.create_sheet("损耗结构分析")
ws.cell(1,1,f"{ENTITY} · 计入损耗结构分析（金额占比=维度计入金额/计入损耗总额）").font=TF
ws.merge_cells("A1:G1")
TYPE_SORT=sorted(TYPES,key=lambda t:-type_loss[t]); CAT_SORT=sorted(CATS,key=lambda c:-cat_loss[c]); RC_SORT=sorted(RC_ORDER,key=lambda r:-rc_loss[r])
for j,h in enumerate(["损耗类型","计入损耗金额（元）","计入事件数","金额占比","占比阈值","结构判定","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,t in enumerate(TYPE_SORT):
    r=4+i
    vals=[t,
      (f"=SUMIFS({SNAP}!$U$4:$U$74,{SNAP}!$G$4:$G$74,A{r})",float(type_loss[t])),
      (f"=SUMIFS({SNAP}!$T$4:$T$74,{SNAP}!$G$4:$G$74,A{r})",type_cnt[t]),
      (f"=B{r}/MAX($B$9,1)",float(TYPE_SHARE[t])),
      (f"={OV}!$B$9",float(TH_TYPE_SHARE)),
      (f"=IF(D{r}>E{r},\"结构异常\",\"正常\")","结构异常" if TYPE_SHARE[t]>TH_TYPE_SHARE else "正常"),
      (f'=IF(F{r}="结构异常","占比超阈值，启动专项防控","—")',"占比超阈值，启动专项防控" if TYPE_SHARE[t]>TH_TYPE_SHARE else "—")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={2:NUM2,3:INT,4:PCT6,5:PCT6}.get(j))
put(ws,9,1,"合计",bold=True)
for col,formula,cached,fmt in [("B","=SUM(B4:B8)",float(CNT_TOTAL),NUM2),("C","=SUM(C4:C8)",64,INT),("D","=SUM(D4:D8)",1.0,PCT6)]:
    put(ws,9,ord(col)-64,(formula,cached),fmt=fmt,bold=True)
for j,h in enumerate(["商品品类","计入损耗金额（元）","计入事件数","金额占比","占比阈值","结构判定","备注"],1): put(ws,11,j,h,bold=True,fill=HDR)
for i,c in enumerate(CAT_SORT):
    r=12+i
    vals=[c,
      (f"=SUMIFS({SNAP}!$U$4:$U$74,{SNAP}!$F$4:$F$74,A{r})",float(cat_loss[c])),
      (f"=SUMIFS({SNAP}!$T$4:$T$74,{SNAP}!$F$4:$F$74,A{r})",cat_cnt[c]),
      (f"=B{r}/MAX($B$18,1)",float(CAT_SHARE[c])),
      (f"={OV}!$B$8",float(TH_CAT_SHARE)),
      (f"=IF(D{r}>E{r},\"结构异常\",\"正常\")","结构异常" if CAT_SHARE[c]>TH_CAT_SHARE else "正常"),
      (f'=IF(F{r}="结构异常","占比超阈值，启动品类专项排查","—")',"占比超阈值，启动品类专项排查" if CAT_SHARE[c]>TH_CAT_SHARE else "—")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={2:NUM2,3:INT,4:PCT6,5:PCT6}.get(j))
put(ws,18,1,"合计",bold=True)
for col,formula,cached,fmt in [("B","=SUM(B12:B17)",float(CNT_TOTAL),NUM2),("C","=SUM(C12:C17)",64,INT),("D","=SUM(D12:D17)",1.0,PCT6)]:
    put(ws,18,ord(col)-64,(formula,cached),fmt=fmt,bold=True)
for j,h in enumerate(["根因ID","根因名称","责任部门","计入损耗金额（元）","计入事件数","金额占比","整改方向"],1): put(ws,20,j,h,bold=True,fill=HDR)
for i,rid in enumerate(RC_SORT):
    r=21+i
    vals=[rid,
      (f"=VLOOKUP(A{r},{JL}!$A$13:$D$18,2,FALSE)",RC[rid]),
      (f"=VLOOKUP(A{r},{JL}!$A$13:$D$18,3,FALSE)",RC_DEPT_DIR[rid][0]),
      (f"=SUMIFS({SNAP}!$U$4:$U$74,{SNAP}!$S$4:$S$74,A{r})",float(rc_loss[rid])),
      (f"=SUMIFS({SNAP}!$T$4:$T$74,{SNAP}!$S$4:$S$74,A{r})",rc_cnt[rid]),
      (f"=D{r}/MAX($D$27,1)",float(RC_SHARE[rid])),
      (f"=VLOOKUP(A{r},{JL}!$A$13:$D$18,4,FALSE)",RC_DEPT_DIR[rid][1])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={4:NUM2,5:INT,6:PCT6}.get(j))
put(ws,27,1,"合计",bold=True)
for col,formula,cached,fmt in [("D","=SUM(D21:D26)",float(CNT_TOTAL),NUM2),("E","=SUM(E21:E26)",64,INT),("F","=SUM(F21:F26)",1.0,PCT6)]:
    put(ws,27,ord(col)-64,(formula,cached),fmt=fmt,bold=True)
put(ws,28,1,"根因占比合计=100%；根因维度无占比阈值，按金额占比排序识别主因。",)
ws.merge_cells("A28:G28"); ws.cell(28,1).font=NF
autowidth(ws,[14,18,12,14,10,12,56]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 6: 异常判定与整改
ws=wb.create_sheet("异常判定与整改")
ws.cell(1,1,f"{ENTITY} · 异常识别与整改建议").font=TF; ws.merge_cells("A1:H1")
put(ws,3,1,"一、经营单元损耗率判定",bold=True); ws.merge_cells("A3:H3")
for j,h in enumerate(["单元ID","单元名称","单元类型","计入损耗金额（元）","损耗率","损耗率阈值","判定","整改建议"],1): put(ws,4,j,h,bold=True,fill=HDR)
UTC="'单元损耗率核算'!$A$4:$J$10"
for i,u in enumerate(UNITS):
    r=5+i
    vals=[u,
      (f"=VLOOKUP(A{r},{UTC},2,FALSE)",UNITS[u][0]),
      (f"=VLOOKUP(A{r},{UTC},3,FALSE)",UNITS[u][1]),
      (f"=VLOOKUP(A{r},{UTC},5,FALSE)",float(UNIT_LOSS[u])),
      (f"=VLOOKUP(A{r},{UTC},7,FALSE)",float(UNIT_RATE[u])),
      (f"=VLOOKUP(A{r},{UTC},8,FALSE)",float(UNIT_THR[u])),
      (f"=VLOOKUP(A{r},{UTC},9,FALSE)","异常" if UNIT_ABN[u] else "正常"),
      (f'=IF(G{r}="异常","损耗率超阈值，排查物流包装/堆存/盘点同步，限期降至阈值内","—")',"损耗率超阈值，排查物流包装/堆存/盘点同步，限期降至阈值内" if UNIT_ABN[u] else "—")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={4:NUM2,5:PCT6,6:PCT6}.get(j))
put(ws,12,1,"异常单元数",bold=True); put(ws,12,8,(f'=COUNTIF(G5:G11,"异常")',2),fmt=INT,bold=True)
put(ws,14,1,"二、损耗结构异常判定",bold=True); ws.merge_cells("A14:H14")
for j,h in enumerate(["维度","项目","计入损耗金额（元）","金额占比","占比阈值","判定","整改建议"],1): put(ws,15,j,h,bold=True,fill=HDR)
TR=f"{ST}!$A$4:$G$8"; CR=f"{ST}!$A$12:$G$17"
STRUCT_ROWS=[("损耗类型",t,TR,type_loss[t],TYPE_SHARE[t],TH_TYPE_SHARE,"占比超阈值，启动专项防控","占比超阈值，启动专项防控" if TYPE_SHARE[t]>TH_TYPE_SHARE else "—") for t in TYPE_SORT]+\
            [("商品品类",c,CR,cat_loss[c],CAT_SHARE[c],TH_CAT_SHARE,"占比超阈值，启动品类专项排查","占比超阈值，启动品类专项排查" if CAT_SHARE[c]>TH_CAT_SHARE else "—") for c in CAT_SORT]
for i,(dim,item,rng,amt,share,thr,note_flag,note_text) in enumerate(STRUCT_ROWS):
    r=16+i
    vals=[dim,item,
      (f"=VLOOKUP(B{r},{rng},2,FALSE)",float(amt)),
      (f"=VLOOKUP(B{r},{rng},4,FALSE)",float(share)),
      (f"=VLOOKUP(B{r},{rng},5,FALSE)",float(thr)),
      (f"=VLOOKUP(B{r},{rng},6,FALSE)","结构异常" if share>thr else "正常"),
      (f"=VLOOKUP(B{r},{rng},7,FALSE)",note_flag if share>thr else "—")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={3:NUM2,4:PCT6,5:PCT6}.get(j))
put(ws,28,1,"三、单笔大额损耗复核清单（计入金额≥8000.00元）",bold=True); ws.merge_cells("A28:H28")
for j,h in enumerate(["事件ID","损耗日期","单元名称","损耗类型","计入损耗金额（元）","台账备注","复核要点"],1): put(ws,29,j,h,bold=True,fill=HDR)
LARGE_NOTE={
 "L-011":"奶粉整批效期临界清仓让利，需效期台账与清仓流水佐证",
 "L-053":"整托运输破损，需承运方事故单与理赔回执核对",
 "L-054":"整托运输破损，同批次承运商索赔单核对",
 "L-055":"奶粉整批过期报废，效期台账与批次记录核对",
 "L-061":"待核实转确认损耗，承运方事故单与复盘记录已闭环",
 "L-063":"仓储破损大额，验收影像与出入库单核对",
}
for i,e in enumerate(LARGE_EVENTS):
    r=30+i
    vals=[e["id"],
      (f"=VLOOKUP(A{r},{SNAP}!$A$4:$V$74,2,FALSE)",to_excel(e["date"])),
      (f"=VLOOKUP(A{r},{SNAP}!$A$4:$V$74,4,FALSE)",UNITS[e["unit"]][0]),
      (f"=VLOOKUP(A{r},{SNAP}!$A$4:$V$74,7,FALSE)",e["ltype"]),
      (f"=VLOOKUP(A{r},{SNAP}!$A$4:$V$74,21,FALSE)",float(e["counted"])),
      (f"=VLOOKUP(A{r},{SNAP}!$A$4:$V$74,13,FALSE)",e["remark"]),
      LARGE_NOTE[e["id"]]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt={2:"yyyy-mm-dd",5:NUM2}.get(j))
put(ws,37,1,"四、待核实登记积压判定",bold=True); ws.merge_cells("A37:H37")
for j,h in enumerate(["指标","数值","阈值","判定","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
put(ws,39,1,"待核实登记占比")
put(ws,39,2,(f'=SUMIFS({SNAP}!$J$4:$J$74,{SNAP}!$K$4:$K$74,"待核实")/MAX(SUM({SNAP}!$J$4:$J$74),1)',float(PEND_REG/REG_TOTAL)),fmt=PCT6)
put(ws,39,3,(f"={OV}!$B$11",float(TH_PENDING_SHARE)),fmt=PCT6)
put(ws,39,4,(f'=IF(B39>C39,"积压预警","正常")',"积压预警" if PEND_REG/REG_TOTAL>TH_PENDING_SHARE else "正常"))
put(ws,39,5,"待核实登记金额/全部登记金额，>15%判定核实积压风险")
put(ws,40,1,"继续核实事件数")
put(ws,40,2,(f'=COUNTIFS({SNAP}!$K$4:$K$74,"待核实",{SNAP}!$R$4:$R$74,"继续核实")',3),fmt=INT)
put(ws,40,3,"—"); put(ws,40,4,"继续核实"); put(ws,40,5,"证据不全暂不计入，限期补证清零")
put(ws,42,1,"五、整改建议汇总",bold=True); ws.merge_cells("A42:H42")
for k,txt in enumerate([
 "异常单元S01（门店）与W01（仓库）损耗率超阈值：优先排查RC1物流包装运输破损与RC2仓储温控堆存，落实包装强度分级、卸货双人复核与承运商索赔闭环，限期降至阈值内。",
 "品类维度奶粉与辅食损耗占比最高：强化效期批次管理与临期预警（提前45天），滞销批次及时让利出清。",
 "类型维度破损损耗占比超40%阈值：开展包装与装卸专项防控，破损影像与验收单逐笔留痕。",
 "待核实登记占比超15%预警线：继续核实事件限期补证清零，非损耗事件完成台账冲正。",
 "6笔单笔大额损耗已逐笔复核留痕，纳入月度损耗复盘与责任部门考核。"],43):
    put(ws,k,1,txt); ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=8)
autowidth(ws,[10,22,10,16,11,12,10,56]); wrap_all(ws,1); ws.freeze_panes="A5"

# Sheet 7: 勾稽校验
ws=wb.create_sheet("勾稽校验")
ws.cell(1,1,f"{ENTITY} · 统计闭合勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
TOT=f"=SUM({SNAP}!$U$4:$U$74)"
checks=[
 ("事件总数",f"=COUNTA({SNAP}!$A$4:$A$74)",f'=COUNTIF({SNAP}!$K$4:$K$74,"已确认")+COUNTIF({SNAP}!$K$4:$K$74,"待核实")',71,INT,"台账行数=已确认+待核实"),
 ("复核结论闭合",f'=COUNTIF({SNAP}!$R$4:$R$74,"确认损耗")+COUNTIF({SNAP}!$R$4:$R$74,"非损耗")+COUNTIF({SNAP}!$R$4:$R$74,"继续核实")',f'=COUNTIF({SNAP}!$K$4:$K$74,"待核实")',14,INT,"三类复核结论=待核实记录数"),
 ("计入事件数",f"=SUM({SNAP}!$T$4:$T$74)",f'=COUNTIF({SNAP}!$K$4:$K$74,"已确认")+COUNTIF({SNAP}!$R$4:$R$74,"确认损耗")',64,INT,"已确认+确认损耗"),
 ("计入金额-单元维度",f"=SUM({UT}!$E$4:$E$10)",TOT,197541.00,NUM2,"单元核算合计=快照计入合计"),
 ("计入金额-类型维度",f"=SUM({ST}!$B$4:$B$8)",TOT,197541.00,NUM2,"类型分布合计=快照计入合计"),
 ("计入金额-品类维度",f"=SUM({ST}!$B$12:$B$17)",TOT,197541.00,NUM2,"品类分布合计=快照计入合计"),
 ("计入金额-根因维度",f"=SUM({ST}!$D$21:$D$26)",TOT,197541.00,NUM2,"根因分布合计=快照计入合计"),
 ("类型占比合计",f"=SUM({ST}!$D$4:$D$8)","=1",1.0,PCT6,"类型占比合计=100%"),
 ("品类占比合计",f"=SUM({ST}!$D$12:$D$17)","=1",1.0,PCT6,"品类占比合计=100%"),
 ("根因占比合计",f"=SUM({ST}!$F$21:$F$26)","=1",1.0,PCT6,"根因占比合计=100%"),
 ("剔除金额勾稽",f"=SUM({SNAP}!$J$4:$J$74)-SUM({SNAP}!$U$4:$U$74)",f'=SUMIFS({SNAP}!$J$4:$J$74,{SNAP}!$R$4:$R$74,"非损耗")+SUMIFS({SNAP}!$J$4:$J$74,{SNAP}!$R$4:$R$74,"继续核实")',10495.00,NUM2,"登记-计入=非损耗+继续核实登记额"),
 ("大额复核勾稽",f"=COUNTIF({SNAP}!$V$4:$V$74,1)","=COUNTA('异常判定与整改'!$A$30:$A$35)",6,INT,"台账大额标记=清单条数"),
 ("复核归类计入金额",f"={GY}!$I$19",f'=SUMIFS({SNAP}!$U$4:$U$74,{SNAP}!$K$4:$K$74,"待核实")',30714.00,NUM2,"归类明细小计=快照待核实计入"),
 ("损耗率勾稽",f"={UT}!$G$11",f"={OV}!$C$21",float(GRAND_RATE),PCT6,"单元合计率=总览综合损耗率"),
]
for i,(name,lf,rf,expected,fmt,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(lf,expected),fmt=fmt)
    put(ws,i,3,(rf,expected),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0.0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过"))
    put(ws,i,6,note)
autowidth(ws,[20,16,16,12,10,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 8: 调查说明（口径+根因对照表）
ws=wb.create_sheet("调查说明")
ws.cell(1,1,f"{ENTITY} · 商品损耗原因调查说明").font=TF; ws.merge_cells("A1:D1")
for k,txt in enumerate([
 "统计期间2026-07-03至2026-09-30（共90天）；门店以期间销售额、仓库以期间出库额为损耗率分母，基数见附件03。",
 "计入口径：登记状态=已确认的事件全部计入；待核实事件按复核结论计入——确认损耗计入，非损耗与继续核实不计入。",
 "复核规则：差异说明非空→非损耗（剔除）；证据完整度=完整且责任部门确认=是→确认损耗（计入并按复核归因建议归因）；其余→继续核实（暂不计入）。",
 "归因规则：计入事件按登记根因或复核归因建议归入RC1~RC6；未计入事件归因标记为不适用。",
 "阈值口径：单元损耗率、品类/类型占比、大额与待核实占比阈值来自附件01/附件05，数值集中列示于『损耗调查总览』B6:B11。",
 "精度口径：金额统一Decimal+ROUND_HALF_UP保留2位小数；损耗率与占比保留6位小数；占比=维度计入金额/计入损耗总额。",
 "平台能力选项数量/顺序以领取时为准，领题后按form_extra.json索引核对。"],3):
    put(ws,k,1,txt); ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
put(ws,11,1,"根因归因对照（RC1~RC6）",bold=True); ws.merge_cells("A11:D11")
for j,h in enumerate(["根因ID","根因名称","责任部门","整改方向"],1): put(ws,12,j,h,bold=True,fill=HDR)
for i,rid in enumerate(RC_ORDER):
    r=13+i
    put(ws,r,1,rid); put(ws,r,2,RC[rid]); put(ws,r,3,RC_DEPT_DIR[rid][0]); put(ws,r,4,RC_DEPT_DIR[rid][1])
put(ws,20,1,"复核证据与差异说明详见附件04；异常识别、大额复核与整改建议详见『异常判定与整改』工作表。",)
ws.merge_cells("A20:D20"); ws.cell(20,1).font=NF
autowidth(ws,[10,30,14,60]); wrap_all(ws,1)

max_err=validate_formula_semantics(wb)
print("formula max_err:",max_err,"sheets:",wb.sheetnames)
out=os.path.join(DEL,"损耗原因调查报告.xlsx")
formula_count=len(EXPECT)
save_cached(wb,out)

# ---------- readback validation ----------
wv=openpyxl.load_workbook(out,data_only=True); wf=openpyxl.load_workbook(out,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
assert wv["损耗调查总览"]["C20"].value == float(CNT_TOTAL)
assert wv["损耗调查总览"]["C27"].value == "RC1"
assert wv["单元损耗率核算"]["I4"].value == "异常" and wv["单元损耗率核算"]["I9"].value == "异常"
assert wv["单元损耗率核算"]["I10"].value == "正常"
assert wv["损耗结构分析"]["F4"].value == "结构异常" and wv["损耗结构分析"]["F12"].value == "结构异常"
assert wv["复核归类明细"]["I19"].value == float(PEND_CNT)
assert all(wv["勾稽校验"].cell(r,5).value == "通过" for r in range(4,18))
assert wv["事件台账快照"]["R15"].value == "确认损耗"  # L-012行
nsx="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(out) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{nsx}}}c"):
                if c.find(f"{{{nsx}}}f") is not None:
                    assert c.find(f"{{{nsx}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
formula_semantics_max_error=max_err
print("readback ok:",formula_count,"formulas,",cached,"cached")

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
TYPE_SORT=sorted(TYPES,key=lambda t:-type_loss[t]); CAT_SORT=sorted(CATS,key=lambda c:-cat_loss[c]); RC_SORT=sorted(RC_ORDER,key=lambda r:-rc_loss[r])
CLOSURE_DIFFS={
 "event_count":len(EVENTS)-(57+14),
 "review_outcome_count":sum(PEND_OUT.values())-14,
 "counted_count":64-(57+PEND_OUT["确认损耗"]),
 "unit_loss_sum":float(sum(UNIT_LOSS.values())-CNT_TOTAL),
 "type_loss_sum":float(sum(type_loss.values())-CNT_TOTAL),
 "cat_loss_sum":float(sum(cat_loss.values())-CNT_TOTAL),
 "rc_loss_sum":float(sum(rc_loss.values())-CNT_TOTAL),
 "type_share_sum":float(sum(TYPE_SHARE.values())-1),
 "cat_share_sum":float(sum(CAT_SHARE.values())-1),
 "rc_share_sum":float(sum(RC_SHARE.values())-1),
 "pending_amount_bridge":float((PEND_REG-PEND_CNT)-(REG_TOTAL-CNT_TOTAL)),
}
assert all(abs(float(v))<1e-9 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "event_total":len(EVENTS),"confirmed_events":57,"pending_events":14,
 "review_outcomes":dict(PEND_OUT),"counted_events":64,
 "registered_loss_total":float(REG_TOTAL),"counted_loss_total":float(CNT_TOTAL),
 "excluded_loss_total":float(REG_TOTAL-CNT_TOTAL),
 "grand_loss_rate":float(GRAND_RATE),"sales_outbound_base_total":float(BASE_TOTAL),
 "unit_loss":{u:float(UNIT_LOSS[u]) for u in UNITS},
 "unit_loss_rate":{u:float(UNIT_RATE[u]) for u in UNITS},
 "unit_loss_rate_pct6":{u:pct6(UNIT_RATE[u]) for u in UNITS},
 "unit_threshold":{u:float(UNIT_THR[u]) for u in UNITS},
 "unit_counted_events":{u:sum(1 for e in EVENTS if e["unit"]==u and e["counted"]>0) for u in UNITS},
 "unit_abnormal":{u:UNIT_ABN[u] for u in UNITS},
 "abnormal_units":[u for u in UNITS if UNIT_ABN[u]],
 "type_loss":{t:float(type_loss[t]) for t in TYPES},
 "type_event_count":{t:type_cnt[t] for t in TYPES},
 "type_share_pct6":{t:pct6(TYPE_SHARE[t]) for t in TYPES},
 "type_anomaly":{t:TYPE_SHARE[t]>TH_TYPE_SHARE for t in TYPES},
 "category_loss":{c:float(cat_loss[c]) for c in CATS},
 "category_event_count":{c:cat_cnt[c] for c in CATS},
 "category_share_pct6":{c:pct6(CAT_SHARE[c]) for c in CATS},
 "category_anomaly":{c:CAT_SHARE[c]>TH_CAT_SHARE for c in CATS},
 "root_cause_loss":{r:float(rc_loss[r]) for r in RC_ORDER},
 "root_cause_event_count":{r:rc_cnt[r] for r in RC_ORDER},
 "root_cause_share_pct6":{r:pct6(RC_SHARE[r]) for r in RC_ORDER},
 "top_root_cause":RC_SORT[0],"top_root_cause_share_pct6":pct6(RC_SHARE[RC_SORT[0]]),
 "large_event_threshold":float(TH_LARGE),"large_events":[e["id"] for e in LARGE_EVENTS],
 "large_event_amounts":{e["id"]:float(e["counted"]) for e in LARGE_EVENTS},
 "pending_registered_total":float(PEND_REG),"pending_counted_total":float(PEND_CNT),
 "pending_registered_share_pct6":pct6(PEND_REG/REG_TOTAL),
 "period":f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}","period_days":PERIOD_DAYS,
 "report_date":REPORT_DATE.isoformat(),
}

skill_desc="零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。"
roles="库存损耗分析师、供应链分析师、财务分析师、仓储运营经理、风控专员、运营总监"
ability_options="损耗事件归集与分类 ||| 损耗率与占比核算 ||| 待核实记录归类 ||| 根因归因分析 ||| 异常阈值判定 ||| 报告结构化输出"

prompt=f"""你是{ENTITY}库存损耗分析师。统计期为{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}（共{PERIOD_DAYS}天），覆盖5家门店与2个仓配中心共7个经营单元。损耗事件台账共71条登记记录，其中57条已确认、14条待核实，需逐条复核后输出《商品损耗原因调查报告.xlsx》，供损耗归因、异常单元整改与防损措施制定使用。

现提供：附件01损耗调查任务书与口径（分类计价、复核规则、阈值矩阵）；附件02门店仓储损耗事件台账（71条，含数量、单位成本、登记金额、登记状态与登记根因）；附件03商品品类与经营基数（7单元期间销售/出库额与损耗率阈值、6品类目录）；附件04待核实损耗记录复核底稿（14条证据、差异说明与复核归因建议）；附件05根因证据与异常阈值矩阵（RC1~RC6归因口径与统计闭合要求）。

请完成：①损耗事件归集与分类，按单元、品类、损耗类型、根因四维归集71条登记记录；②待核实记录归类，按「差异说明非空→非损耗；证据完整且责任确认→确认损耗；否则继续核实」逐条复核，确认损耗计入、其余不计入；③损耗率与占比核算，计入损耗金额=登记金额×计入标记，门店损耗率=计入金额/期间销售额、仓库=计入金额/期间出库额，品类与类型占比=维度计入金额/计入损耗总额；④异常阈值判定，单元损耗率超门店0.800000%/仓库0.500000%、品类占比超30%、类型占比超40%、单笔计入金额≥8000.00元、待核实登记占比超15%均须识别；⑤根因归因分析，计入事件按登记根因或复核归因建议归入RC1~RC6并排序；⑥整改建议输出，针对异常单元、结构异常、根因主因与大额事件给出可执行建议；⑦全部分项金额与占比勾稽闭合，差异为0。

注意：本题调查商品损耗原因与归因，不核算损耗经济损失金额以外的赔偿、不执行防损设备部署。所有金额用Decimal与ROUND_HALF_UP保留2位小数，损耗率与占比保留6位小数；71条事件、14条复核、64条计入与四维金额合计必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《商品损耗原因调查报告》目标结论
（{ENTITY} · 统计期{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()} · 报告基准日{REPORT_DATE.isoformat()}）

一、总体结论
损耗事件台账71条=已确认57条+待核实14条，登记损耗金额合计208036.00元。14条待核实记录复核结论为确认损耗7条、非损耗4条、继续核实3条；计入口径下计入事件64条、计入损耗金额197541.00元，剔除金额10495.00元。期间销售/出库额基数合计36800000.00元，综合损耗率0.536796%。

二、单元损耗率与异常判定
7个经营单元计入损耗金额：S01徐汇店42685.00元（损耗率0.889271%）、S02浦东店15211.00元（0.422528%）、S03杭州西湖店15700.00元（0.523333%）、S04南京新街口店6697.00元（0.279042%）、S05苏州园区店5982.00元（0.299100%）、W01上海青浦仓86496.00元（0.720800%）、W02杭州余杭仓24770.00元（0.275222%）。异常单元2个：S01门店超0.800000%阈值、W01仓库超0.500000%阈值，其余5个正常。

三、结构异常
按损耗类型：破损损耗92620.00元占46.886469%（超40%阈值，结构异常）、过期损耗53197.00元占26.929599%、退货损耗19553.00元占9.898198%、临期降价损耗16932.00元占8.571385%、盘亏损耗15239.00元占7.714348%。按商品品类：奶粉与辅食115211.00元占58.322576%（超30%阈值，结构异常）、纸尿裤与湿巾31914.00元占16.155634%、服饰鞋帽20288.00元占10.270273%、喂养用品11628.00元占5.886373%、洗护用品11170.00元占5.654522%、玩具与益智7330.00元占3.710622%。结构异常项合计2项。

四、根因归因
计入事件按RC1~RC6归因：RC1物流包装与运输破损86975.00元占44.028835%（最大根因，14条）、RC3临期预警与下架滞后70129.00元占35.500985%、RC5退货验收与复核缺失19553.00元占9.898198%、RC4门店盘点与库存同步缺失10384.00元占5.256630%、RC2仓储温控与堆存管理5645.00元占2.857635%、RC6收银录入与系统差异4855.00元占2.457718%。根因占比合计100.000000%。

五、阈值与大额复核
待核实登记金额41209.00元占全部登记金额19.808591%，超15%预警线，核实积压风险成立。单笔计入金额≥8000.00元的大额事件共6笔：L-011（12400.00元）、L-053（29400.00元）、L-054（9120.00元）、L-055（12960.00元）、L-061（18560.00元，待核实转确认损耗）、L-063（8100.00元），均已逐笔复核留痕。继续核实3条（L-023、L-043、L-062）暂不计入、列入后续追查。

六、整改建议
S01与W01损耗率超阈值，优先排查RC1物流包装运输破损与RC2仓储温控堆存，落实包装强度分级、卸货双人复核与承运商索赔闭环；奶粉与辅食品类占比最高，强化效期批次管理与临期预警（提前45天）；破损类型占比超阈值，开展包装与装卸专项防控；待核实登记占比超15%预警线，继续核实事件限期补证清零；6笔大额损耗纳入月度复盘与责任部门考核。

七、交付要求
交付物须含损耗调查总览、事件台账快照（71条复核结论与计入标记公式推导）、待核实复核归类明细（14条）、单元损耗率核算（7单元+基数阈值对照）、损耗结构分析（类型/品类/根因三维）、异常判定与整改（单元判定、结构判定、大额清单、积压判定、建议汇总）、勾稽校验（14项全部通过）、调查说明（口径与RC对照）。71条事件、14条复核、64条计入、四维金额合计197541.00元、三类占比合计100.000000%、14项勾稽差均为0。"""

steps=[
 "锁定口径：以附件01为准确定损耗分类计价、复核三分支规则、单元/品类/类型占比与大额阈值；统计期2026-07-03至2026-09-30，金额Decimal+ROUND_HALF_UP两位、比率6位小数。",
 "复核归类：对14条待核实记录逐条应用「差异说明非空→非损耗；证据完整且责任确认→确认损耗；否则继续核实」，得确认损耗7、非损耗4、继续核实3，确认损耗按复核归因建议归入RC1~RC6。",
 "计入口径：已确认57条全部计入，确认损耗7条计入，非损耗4条与继续核实3条剔除；计入事件64条、计入金额197541.00元、登记金额208036.00元、剔除10495.00元。",
 "损耗率核算：门店以期间销售额、仓库以期间出库额为分母，7单元损耗率保留6位小数，判定S01（0.889271%>0.8%）与W01（0.720800%>0.5%）异常。",
 "结构与阈值：按类型/品类/根因三维计算计入金额与占比，识别破损损耗46.886469%>40%、奶粉与辅食58.322576%>30%两项结构异常，列示≥8000.00元大额事件6笔与待核实登记占比19.808591%>15%预警。",
 "归因与报告：按RC1~RC6汇总计入金额并排序（RC1物流包装运输破损44.028835%为主因），输出异常单元/结构/大额整改建议，完成单元/类型/品类/根因四维金额与占比勾稽，14项校验差异为0。",
]

rubrics=[
 ["损耗事件归集与分类完整","71条事件逐条归集并按单元/品类/损耗类型分类；登记状态分已确认57条、待核实14条；登记损耗金额=数量×单位成本复算，合计208036.00元","归集是全链路底座，分类维度决定后续率、占比与根因核算的口径","附件02损耗事件台账、交付物事件台账快照","事件71条、登记金额208036.00元，容差±0.01；计数容差±0","允许调整列顺序或合并展示，但事件ID、日期、单元、品类、类型、数量、成本、金额必须逐条可追溯","只给合计不列明细、漏掉待核实14条或按售价而非进货成本计价——归集失败"],
 ["待核实记录归类规则适用正确","14条待核实记录逐条复核：差异说明非空→非损耗4条；证据完整且责任确认→确认损耗7条；其余→继续核实3条；确认损耗计入并按复核归因建议归因","待核实归类是计入口径的唯一裁决点，规则顺序与证据字段决定金额去向","附件04复核底稿、交付物复核归类明细/事件台账快照","14=7+4+3；确认损耗计入金额30714.00元，容差±0.01；计数容差±0","允许补充证据摘要解读，但三分支规则、计入标记与归因建议不得改变","把全部待核实计入、只按金额大小剔除或确认损耗仍沿用登记根因——归类错误"],
 ["计入口径与金额勾稽闭合","计入=已确认57+确认损耗7=64条，计入损耗金额197541.00元；剔除非损耗+继续核实登记金额10495.00元；登记208036.00-计入197541.00=10495.00，桥接差0","计入口径决定损耗率分子，桥接差非零说明归类或金额计算错误","交付物事件台账快照/勾稽校验/损耗调查总览","计入64条、计入金额197541.00元、剔除10495.00元，容差±0.01","允许增设剔除原因分析，但计入/剔除条数与金额必须闭合","用登记总额直接算损耗率、漏剔非损耗4条或继续核实3条——口径错误"],
 ["单元损耗率核算与阈值判定正确","7单元分别以期间销售额（门店）/出库额（仓库）为分母；S01徐汇店0.889271%>0.800000%、W01青浦仓0.720800%>0.500000%判异常，其余5单元正常；综合损耗率0.536796%","分母口径混用会扭曲门店与仓库可比性，阈值判定驱动整改队列","附件03经营基数、交付物单元损耗率核算/异常判定与整改","异常单元2个；S01计入42685.00元、W01计入86496.00元；综合率0.536796%，容差±0.000001","允许增加同比或排名列，但分母、阈值与6位小数不得改变","用统一基数做分母、把仓库按门店0.8%判或损耗率只留2位小数——核算错误"],
 ["类型品类占比核算与结构异常判定正确","三维占比分母均为计入损耗总额197541.00元；破损损耗92620.00元占46.886469%>40%判结构异常；奶粉与辅食115211.00元占58.322576%>30%判结构异常；类型/品类/根因占比合计均=100.000000%","占比识别结构性风险源，阈值判定决定是否启动专项排查","交付物损耗结构分析","破损46.886469%、奶粉58.322576%；三类占比合计=100%，容差±0.000001","允许增设集中度或环比指标，但占比分母、阈值与异常标记不得改变","占比用登记总额作分母、漏判破损或奶粉超阈值、占比合计≠100%——结构判定错误"],
 ["根因归因完整且主因识别正确","计入事件按RC1~RC6归因并排序：RC1物流包装与运输破损86975.00元占44.028835%为最大根因（14条），RC3临期预警与下架滞后70129.00元占35.500985%次之；非计入事件不归因","根因归因把损耗金额映射到责任部门与整改方向，是调查结论的落点","附件05根因矩阵、交付物损耗结构分析根因块","RC1=86975.00元/44.028835%，根因占比合计=100%，容差±0.000001；计数容差±0","允许调整根因名称表述，但RC口径、金额与排序不得改变","未计入事件混入根因、只归因不计金额或主因识别错误——归因失败"],
 ["异常阈值判定完整","单元损耗率超阈值2个、品类占比超30%为1项、类型占比超40%为1项、单笔计入金额≥8000.00元共6笔、待核实登记占比19.808591%>15%判积压预警；合计结构异常项2项","阈值判定是把核算结果转化为行动清单的门禁，任一漏判都会延误整改","附件05阈值矩阵、交付物异常判定与整改/损耗调查总览","异常单元2、结构异常2、大额6笔、待核实占比19.808591%，容差±0.000001","允许调整判定表述，但阈值数值、判定结果与清单条数不得改变","漏列L-061（待核实转确认仍≥8000）或用登记口径把非计入事件列入——阈值判定错误"],
 ["整改建议可执行且有数据支撑","针对S01/W01异常单元、奶粉与辅食品类、破损损耗类型、RC1/RC3主因、大额6笔与核实积压给出责任部门对口的整改动作","整改建议必须从实算结果导出，空泛表述不能指导落地","交付物异常判定与整改","建议须覆盖异常单元、结构异常、主因与积压四类，容差不适用","允许合并或重组建议，但每条须对应具体单元/品类/类型/根因/事件","只复述结论无数据支撑、建议绕过复核规则或与根因归因矛盾——建议无效"],
 ["报告结构化输出与勾稽闭合","交付物含损耗调查总览、事件台账快照、复核归类明细、单元损耗率核算、损耗结构分析、异常判定与整改、勾稽校验、调查说明8个工作表；71条事件、14条复核、64条计入、四维金额合计、三类占比合计与14项勾稽全部闭合","结构化底稿是审计与复核依据，勾稽差非零即报告不可信","交付物全部工作表、勾稽校验","14项勾稽全部通过、差异=0；四维金额合计197541.00元","允许调整工作表顺序或增列，但复核结论、计入标记、四维金额与占比必须可追溯","合并成单表无明细、缺勾稽校验或分项合计≠总额——结构化失败"],
 ["损耗治理洞察与复盘机制（加分项）","提出至少1条基于实算结果的治理建议，如将RC1物流包装运输破损（44.028835%）纳入承运商考核、对S01/W01设月度损耗率复盘、把继续核实3条纳入证据补齐SLA、或对奶粉与辅食品类建立效期批次预警","加分项考察把调查底稿转化为持续治理机制的能力","交付物损耗调查总览/异常判定与整改/调查说明","建议必须引用具体单元、品类、类型、根因或金额占比，不得为空泛表述","允许其他等价洞察，如按责任部门分解整改或建立损耗预算","只复述结论、无数据支撑，或建议绕过复核规则直接核销——不构成加分"],
]

spec={
 "tid":TID,"s2":"零售损耗与防损工作流","s3":"调查商品损耗原因","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年零售损耗与防损运营经验，主导过连锁母婴零售门店与仓配中心的损耗调查、根因归因与整改复盘；熟悉损耗事件归集分类、待核实记录复核、单元损耗率与品类/类型/根因占比核算、异常阈值判定与大额复核；能够把71条事件级证据台账转化为可审计、可复算、可执行的商品损耗原因调查报告。",
 "prompt":prompt,
 "attach_list":"附件01_损耗调查任务书与口径.xlsx；附件02_门店仓储损耗事件台账.xlsx；附件03_商品品类与经营基数.xlsx；附件04_待核实损耗记录.xlsx；附件05_根因证据与异常阈值矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为商品损耗原因调查不是单表损益展示。附件01固化损耗分类计价、复核三分支规则、占比与大额阈值；附件02提供71条事件的数量、单位成本、登记金额、状态与登记根因，是归集与计价底表；附件03提供7个单元期间销售/出库额与品类目录，是损耗率分母与品类维度依据；附件04提供14条待核实记录的证据摘要、完整度、责任确认、差异说明与复核归因建议，是归类裁决输入；附件05提供RC1~RC6根因口径、异常阈值矩阵与统计闭合要求。缺任一附件，复核归类、损耗率、占比、根因或勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"商品损耗原因调查报告.xlsx（deliverables/，8个工作表：损耗调查总览/事件台账快照/复核归类明细/单元损耗率核算/损耗结构分析/异常判定与整改/勾稽校验/调查说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出期间、阈值、复核分布与核心结论；事件台账快照保留71条事件的复核结论、归因根因、计入标记与计入金额公式推导；复核归类明细保留14条待核实记录的证据字段与归类结果；单元损耗率核算给出7单元分母、计入金额、损耗率、阈值与判定；结构分析给出类型/品类/根因三维金额、占比与结构判定；异常判定与整改给出单元判定、结构判定、大额清单、积压判定与整改建议；勾稽校验闭合14项；说明表保存口径与RC对照。该底稿是损耗归因、异常整改与防损措施制定的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"库存损耗分析师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="损耗事件归集与分类 \\|\\|\\| 损耗率与占比核算 \\|\\|\\| 待核实记录归类 \\|\\|\\| 根因归因分析 \\|\\|\\| 异常阈值判定 \\|\\|\\| 报告结构化输出 [6/6]"
task_md=f'''---
title: 调查商品损耗原因 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调查商品损耗原因 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 调查商品损耗原因 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 商品损耗原因调查。统计期2026-07-03至2026-09-30（90天），覆盖5家门店与2个仓配中心共7个经营单元。损耗事件台账71条=已确认57条+待核实14条，需先逐条复核归类，再按计入口径核算单元损耗率、三维结构占比与根因归因，输出《商品损耗原因调查报告.xlsx》。

## 与同波其他题区隔

- 本题只做**损耗原因调查与归因**，不做损耗计价方案重构、不做防损措施立项、不执行赔付或权限操作。
- 核心证据是71条事件级台账、14条待核实复核底稿、7单元经营基数与RC1~RC6根因矩阵。
- 结论为单元异常判定、结构异常判定、根因排序与整改建议；复核三分支（确认损耗/非损耗/继续核实）是计入口径的唯一裁决点。
- 场景锚点为统计期损耗调查，不是异常退款识别、防损措施制定或效果监控。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 事件：71条=已确认57+待核实14；登记损耗金额208036.00元；待核实登记41209.00元。
- 复核结论：确认损耗7、非损耗4、继续核实3；计入64条=57+7，计入金额197541.00元，剔除10495.00元。
- 综合损耗率0.536796%（基数36800000.00元）；异常单元2个：S01徐汇店0.889271%、W01青浦仓0.720800%。
- 结构异常2项：破损损耗占46.886469%>40%、奶粉与辅食占58.322576%>30%。
- 根因：RC1物流包装与运输破损86975.00元占44.028835%为最大根因，RC3临期预警与下架滞后70129.00元占35.500985%次之。
- 阈值：大额事件6笔（L-011/L-053/L-054/L-055/L-061/L-063）；待核实登记占比19.808591%>15%预警。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_损耗调查任务书与口径.xlsx、附件02_门店仓储损耗事件台账.xlsx、附件03_商品品类与经营基数.xlsx、附件04_待核实损耗记录.xlsx、附件05_根因证据与异常阈值矩阵.xlsx
- `deliverables/`（1）：商品损耗原因调查报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 调查商品损耗原因 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调查商品损耗原因

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 调查商品损耗原因 |
| 场景 | 统计期损耗调查：71条事件归集、14条待核实复核归类、单元损耗率与三维占比核算、根因归因与整改建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：损耗事件归集与分类、损耗率与占比核算、待核实记录归类、根因归因分析、异常阈值判定、报告结构化输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 统计期：2026-07-03至2026-09-30（90天）；基数：门店销售额、仓库出库额，合计36800000.00元。
- 对象：5家门店+2个仓配中心=7个经营单元；71条损耗事件=已确认57+待核实14。
- 复核三分支：差异说明非空→非损耗；证据完整且责任确认→确认损耗；否则→继续核实。
- 计入口径：已确认+确认损耗计入；非损耗与继续核实不计入；计入64条、197541.00元。
- 阈值：门店损耗率>0.800000%、仓库>0.500000%；品类占比>30%、类型占比>40%；单笔≥8000.00元；待核实登记占比>15%。
- 根因：RC1~RC6归因，计入事件按登记根因或复核归因建议归入，未计入不适用。

## 与同波题目的实质区隔

本题是「调查商品损耗原因」P1题，不进入防损措施制定、损耗预算编制、设备部署或赔付执行。与识别异常退款行为题目相比，本题对象是库存损耗事件而非退款订单；与制定零售防损措施题目相比，本题只做原因调查与归因，不输出防损方案；与监控防损措施效果题目相比，本题是单期调查底稿，不做期间对比与效果分档。

## 关键数字（stats.json实算）

- 事件：71条=已确认57+待核实14；登记金额208036.00元；待核实登记41209.00元。
- 复核：确认损耗7、非损耗4、继续核实3；计入64条=57+7，计入金额197541.00元，剔除10495.00元。
- 损耗率：综合0.536796%；异常单元S01徐汇店0.889271%、W01青浦仓0.720800%。
- 结构：破损损耗占46.886469%>40%结构异常；奶粉与辅食占58.322576%>30%结构异常；结构异常项合计2。
- 根因：RC1物流包装与运输破损86975.00元占44.028835%最大，RC3临期预警与下架滞后70129.00元占35.500985%次之；根因占比合计100.000000%。
- 阈值：大额事件6笔；待核实登记占比19.808591%>15%预警。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_损耗调查任务书与口径.xlsx、附件02_门店仓储损耗事件台账.xlsx、附件03_商品品类与经营基数.xlsx、附件04_待核实损耗记录.xlsx、附件05_根因证据与异常阈值矩阵.xlsx
- deliverables/：商品损耗原因调查报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,
 "period_start":PERIOD_START.isoformat(),"period_end":PERIOD_END.isoformat(),"period_days":PERIOD_DAYS,
 "report_date":REPORT_DATE.isoformat(),
 "unit_thresholds":{"store":float(TH_STORE),"warehouse":float(TH_WH)},
 "share_thresholds":{"category":float(TH_CAT_SHARE),"type":float(TH_TYPE_SHARE)},
 "large_event_threshold":float(TH_LARGE),"pending_share_threshold":float(TH_PENDING_SHARE),
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","events":len(EVENTS),"counted_events":64,"counted_loss_total":float(CNT_TOTAL),"grand_loss_rate":pct6(GRAND_RATE),"abnormal_units":[u for u in UNITS if UNIT_ABN[u]],"top_root_cause":RC_SORT[0]},ensure_ascii=False))
