#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037519275380516 核验门店库存差异（棉朵BloomBaby 华东8店×30SKU 2026-10月度核验）。"""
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

TID = "7709037519275380516"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
AUDIT_DATE = date(2026, 10, 31)            # 月度核验基准日：ERP期末账面与实盘盘点同日
PERIOD_S, PERIOD_E = date(2026, 10, 1), date(2026, 10, 31)
# 行级差异分级界（|差异率|=|差异数量|/账面数量）
GRADE1, GRADE2 = 0.05, 0.02
# 店级可售率影响分级界（|差异率|=|差异金额|/账面金额）
IMP_HIGH, IMP_MID = 0.03, 0.01
IMP_HIGH_SKU, IMP_MID_SKU = 3, 1
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# ---------- 主数据 ----------
# (门店ID, 店名, 省份, 城市, 区域, 面积㎡, 库存规模系数, 差异概率%)
STORES = [
 ("SH-01","棉朵上海五角场店","上海市","上海市","杨浦区五角场",380,1.15,36),
 ("SH-02","棉朵上海徐汇店","上海市","上海市","徐汇区徐家汇",320,1.05,32),
 ("SH-03","棉朵上海浦东店","上海市","上海市","浦东新区张江",300,0.95,14),
 ("HZ-01","棉朵杭州西湖店","浙江省","杭州市","西湖区文三路",350,1.10,34),
 ("HZ-02","棉朵杭州滨江店","浙江省","杭州市","滨江区江南大道",310,1.00,30),
 ("HZ-03","棉朵杭州萧山店","浙江省","杭州市","萧山区市心北路",290,0.90,28),
 ("NJ-01","棉朵南京仙林店","江苏省","南京市","栖霞区仙林大道",300,1.05,38),
 ("NJ-02","棉朵南京鼓楼店","江苏省","南京市","鼓楼区中山北路",270,0.85,22),
]
# (SKU编码, 名称, 类别, 成本单价, 基准库存量)
SKU_DEFS = [
 ("NP-01","棉朵有机羊奶粉3段 800g","奶粉",268.00,110),("NP-02","棉朵有机牛奶粉2段 900g","奶粉",238.00,100),
 ("NP-03","棉朵羊奶粉1段 850g","奶粉",258.00,95),("NP-04","棉朵牛奶粉3段 900g","奶粉",218.00,105),
 ("NP-05","棉朵羊奶粉2段 800g","奶粉",248.00,90),("NP-06","棉朵牛奶粉1段 900g","奶粉",208.00,115),
 ("DU-01","棉朵一级纸尿裤NB码 52片","纸尿裤",108.00,140),("DU-02","棉朵二级纸尿裤S码 58片","纸尿裤",118.00,135),
 ("DU-03","棉朵纸尿裤M码 62片","纸尿裤",128.00,130),("DU-04","棉朵拉拉裤L码 26片","纸尿裤",138.00,125),
 ("DU-05","棉朵纸尿裤XL码 24片","纸尿裤",148.00,110),("DU-06","棉朵纸尿裤NB-S组合装","纸尿裤",168.00,95),
 ("SJ-01","棉朵柔湿巾80抽","湿巾",32.00,160),("SJ-02","棉朵加厚湿巾60抽","湿巾",28.00,150),
 ("SJ-03","棉朵婴儿湿巾大包装","湿巾",45.00,120),("SJ-04","棉朵口手湿巾30抽","湿巾",22.00,140),
 ("SJ-05","棉朵湿巾补充装","湿巾",38.00,130),
 ("XH-01","棉朵婴儿沐浴露500ml","洗护",68.00,85),("XH-02","棉朵婴儿洗发水300ml","洗护",58.00,80),
 ("XH-03","棉朵婴儿润肤乳200ml","洗护",88.00,75),("XH-04","棉朵护臀膏40g","洗护",45.00,70),
 ("XH-05","棉朵婴儿泡泡浴露400ml","洗护",52.00,78),
 ("FC-01","棉朵婴儿米粉225g","辅食",35.00,95),("FC-02","棉朵果泥吸吸90g","辅食",42.00,90),
 ("FC-03","棉朵蔬菜泥100g","辅食",38.00,88),("FC-04","棉朵婴儿营养面条200g","辅食",48.00,80),
 ("QJ-01","棉朵PPSU奶瓶300ml","喂养器具",128.00,60),("QJ-02","棉朵硅胶奶嘴Y型","喂养器具",36.00,65),
 ("QJ-03","棉朵辅食硅胶碗","喂养器具",45.00,55),("QJ-04","棉朵婴儿学饮杯260ml","喂养器具",68.00,58),
]
CATEGORIES = ["奶粉","纸尿裤","湿巾","洗护","辅食","喂养器具"]
CAUSES = ["销售未扣减","退货未上架","调拨未入账","残损漏报","系统同步延迟"]
# 归因方向：正=账面虚增（账面>实盘），负=账面虚减（实盘>账面）
CAUSE_DIR = {"销售未扣减":1,"退货未上架":1,"调拨未入账":-1,"残损漏报":1,"系统同步延迟":0}
POS_CAUSES = ["销售未扣减","退货未上架","残损漏报","系统同步延迟"]
DOC_TYPE = {"销售未扣减":"POS小票","退货未上架":"退货单","调拨未入账":"调拨单",
            "残损漏报":"残损登记单","系统同步延迟":"同步批次"}
DOC_STATUS = {"销售未扣减":"待ERP扣减","退货未上架":"待上架","调拨未入账":"待入账",
              "残损漏报":"待报损","系统同步延迟":"同步中"}
COUNTERS = {"POS":0,"TH":0,"DB":0,"CS":0,"TT":0}
DOC_PREFIX = {"销售未扣减":"POS","退货未上架":"TH","调拨未入账":"DB","残损漏报":"CS","系统同步延迟":"TT"}
COUNTERS = {k:0 for k in DOC_PREFIX.values()}
AUDITORS = ["王丽娟","张慧敏","刘志强","陈静怡","杨海波","赵雪梅","孙立群","周文斌"]
# 店级调参：MAG_SCALE 差异量级系数；OVERSHOOT_TAKE 每店超卖SKU目标数（0=不制造超卖行）
MAG_SCALE = [1.0, 1.0, 0.7, 1.0, 1.0, 1.0, 1.6, 1.0]
OVERSHOOT_TAKE = [2, 1, 0, 1, 1, 2, 3, 1]

# ---------- 逐行生成 ----------
def grade_of(rate):
    a = abs(rate)
    if a >= GRADE1: return "一级差异"
    if a >= GRADE2: return "二级差异"
    if a > 0: return "三级差异"
    return "无差异"

def sign_of(cause, i, j, c):
    if CAUSE_DIR[cause] == 1: return 1
    if CAUSE_DIR[cause] == -1: return -1
    return 1 if (i + j + c) % 2 == 0 else -1   # 系统同步延迟双向

def make_diff(i, j, B, unclosed, salt):
    """返回 (causes, Dv)。unclosed=True 时归因流水只解释部分差异，其余为账务差错残差。"""
    if unclosed:
        Dt = 5 + (i * 11 + j * 13 + salt * 7) % 11          # 目标差异 5~15
        resid = 2 + (i * 7 + j * 5 + salt * 3) % 4          # 未解释残差 2~5
        S = max(Dt - resid, 2)                              # 归因解释量
        k = 1 + (i + j + salt) % 2                          # 1~2 个原因
        start = (i * 2 + j * 3 + salt) % 4
        pidx = [(start + t) % 4 for t in range(k)]
        base_q, rem = divmod(S, k)
        causes = {}
        for t, pi in enumerate(pidx):
            causes[POS_CAUSES[pi]] = causes.get(POS_CAUSES[pi], 0) + base_q + (1 if t < rem else 0)
        return causes, Dt
    k = 1 + (i * 3 + j * 5 + salt) % 3                      # 1~3 个原因
    start = (i * 5 + j * 2 + salt * 2) % 5
    cidx = [(start + t) % 5 for t in range(k)]
    causes = {}
    for c in cidx:
        cname = CAUSES[c]
        m = 1 + (i * 7 + j * 3 + c * 11 + salt * 5) % 4
        if (i * 5 + j * 3 + c * 7 + salt) % 11 == 0:
            m += 5 + (i * 3 + j * 7 + c + salt) % 8         # 少量大额差异
        m = max(1, int(round(m * MAG_SCALE[i])))
        causes[cname] = causes.get(cname, 0) + sign_of(cname, i, j, c) * m
    Dv = sum(causes.values())
    while B - Dv < 3 and any(abs(v) > 1 for v in causes.values()):
        big = max(causes, key=lambda x: abs(causes[x]))
        causes[big] -= 1 if causes[big] > 0 else -1
        if causes[big] == 0:
            del causes[big]
        Dv = sum(causes.values())
    if not causes:
        return {}, 0
    return causes, Dv

ROWS = []
for i, (sid, sname, prov, city, dist, area, factor, dpct) in enumerate(STORES):
    for j, (code, name, cat, price, base) in enumerate(SKU_DEFS):
        B = int(round(base * factor * (1 + ((i * 7 + j * 13) % 11 - 5) / 50.0)))
        B = max(B, 30)
        L = int(round(B * (0.05 + ((i * 7 + j * 11) % 30) / 100.0)))
        L = min(L, int(B * 0.6))
        h = (i * 31 + j * 17) % 100
        is_diff = h < dpct
        unclosed = is_diff and ((i * 13 + j * 7) % 9 == 0)
        # salt 重试：保证 |差异率| 不落入分级边界带（±0.0015）且实盘数量为正
        salt = 0
        while True:
            if is_diff:
                causes, Dv = make_diff(i, j, B, unclosed, salt)
            else:
                causes, Dv = {}, 0
            P = B - Dv
            rate = abs(Dv) / B if Dv else 0.0
            if P >= 3 and (Dv == 0 or all(abs(rate - b) > 0.0015 for b in (GRADE1, GRADE2))):
                break
            salt += 1
            assert salt < 40, (sid, code, B, Dv)
        ROWS.append(dict(sid=sid, sname=sname, prov=prov, city=city, dist=dist, area=area,
                         code=code, name=name, cat=cat, price=price, B=B, P=P, L=L,
                         causes={k2: v for k2, v in causes.items() if v != 0},
                         D=Dv, unclosed=unclosed))
# 超卖SKU工程：每店选1~2个正差异行，锁单=实盘 → 实盘可售=0、账面可售=D>0
oversell_marks = []
for i in range(8):
    cand = [r for r in ROWS if r["sid"] == STORES[i][0] and r["D"] > 0]
    cand.sort(key=lambda r: (r["code"],))
    take = OVERSHOOT_TAKE[i]
    for r in cand[:take]:
        r["L"] = r["P"]
        oversell_marks.append((r["sid"], r["code"]))

# ---------- 归因流水生成（确定性拆分，合计=归因数量） ----------
def split_qty(q, i, j, c):
    a = abs(q)
    if a <= 1: return [q]
    k = 3 if a >= 8 and (i + j + c) % 4 == 0 else (2 if (i + j + c) % 3 else 1)
    if k == 1: return [q]
    s = 1 if q > 0 else -1
    parts = []
    left = a
    for t in range(k - 1):
        p = a // k + (1 if t < a % k else 0)
        parts.append(s * p); left -= p
    parts.append(s * left)
    assert sum(parts) == q
    return parts

TXNS = []
tn = 0
for i, (sid, *_rest) in enumerate(STORES):
    for j, (code, *_s) in enumerate(SKU_DEFS):
        row = next(r for r in ROWS if r["sid"] == sid and r["code"] == code)
        for cname, qty in row["causes"].items():
            for t, part in enumerate(split_qty(qty, i, j, CAUSES.index(cname))):
                tn += 1
                day = PERIOD_S + timedelta(days=(i * 7 + j * 5 + t * 11 + abs(qty)) % 31)
                pfx = DOC_PREFIX[cname]
                COUNTERS[pfx] += 1
                TXNS.append(dict(id=f"YCL-{tn:04d}", date=day, store=sid, sku=code,
                                 cause=cname, qty=part,
                                 docno=f"{pfx}-202610-{COUNTERS[pfx]:03d}",
                                 dtype=DOC_TYPE[cname], status=DOC_STATUS[cname]))

# ---------- 汇总与断言 ----------
G = lambda r, k: r[k]
for r in ROWS:
    r["diff_amt"] = money(r["D"] * r["price"])
    r["book_amt"] = money(r["B"] * r["price"])
    r["phys_amt"] = money(r["P"] * r["price"])
    r["rate"] = r["D"] / r["B"]
    r["grade"] = grade_of(r["rate"])
    r["cause_amt"] = {c: money(q * r["price"]) for c, q in r["causes"].items()}
    r["cause_qty_sum"] = sum(r["causes"].values())
    r["resid_qty"] = r["D"] - r["cause_qty_sum"]
    r["resid_amt"] = money(r["resid_qty"] * r["price"])
    r["book_avail"] = max(r["B"] - r["L"], 0)
    r["phys_avail"] = max(r["P"] - r["L"], 0)
    r["oversell"] = 1 if (r["book_avail"] > 0 and r["phys_avail"] == 0) else 0
    r["book_avail_amt"] = money(r["book_avail"] * r["price"])
    r["phys_avail_amt"] = money(r["phys_avail"] * r["price"])
    r["over_amt"] = r["diff_amt"] if r["D"] > 0 else D("0.00")
    r["under_amt"] = -r["diff_amt"] if r["D"] < 0 else D("0.00")

# 断言：流水合计=归因数量
from collections import defaultdict
TXN_SUM = defaultdict(int)
for t in TXNS:
    TXN_SUM[(t["store"], t["sku"], t["cause"])] += t["qty"]
for r in ROWS:
    for c, q in r["causes"].items():
        assert TXN_SUM[(r["sid"], r["code"], c)] == q, (r["sid"], r["code"], c)
assert len(ROWS) == 240 and len(STORES) == 8 and len(SKU_DEFS) == 30

DIFF_ROWS = [r for r in ROWS if r["D"] != 0]
CLOSED_ROWS = [r for r in DIFF_ROWS if r["resid_qty"] == 0]
UNCLOSED_ROWS = [r for r in DIFF_ROWS if r["resid_qty"] != 0]
GRADE_CNT = Counter(r["grade"] for r in ROWS)
CAUSE_QTY = {c: sum(r["causes"].get(c, 0) for r in ROWS) for c in CAUSES}
CAUSE_AMT = {c: money(sum(r["cause_amt"].get(c, D("0.00")) for r in ROWS)) for c in CAUSES}
RESID_AMT = money(sum((r["resid_amt"] for r in ROWS), D("0.00")))
BOOK_TOT = money(sum((r["book_amt"] for r in ROWS), D("0.00")))
PHYS_TOT = money(sum((r["phys_amt"] for r in ROWS), D("0.00")))
DIFF_TOT = money(sum((r["diff_amt"] for r in ROWS), D("0.00")))
assert DIFF_TOT == BOOK_TOT - PHYS_TOT, (DIFF_TOT, BOOK_TOT - PHYS_TOT)   # 金额勾稽差=0
# 边界安全：差异率/店级指标距阈值足够远
for r in ROWS:
    for b in (GRADE1, GRADE2):
        assert abs(abs(r["rate"]) - b) > 0.0015, (r["sid"], r["code"], r["rate"])

# ---------- 门店级聚合 ----------
def impact_of(srows):
    diff_amt = money(sum((r["diff_amt"] for r in srows), D("0.00")))
    book_amt = money(sum((r["book_amt"] for r in srows), D("0.00")))
    rate = float(diff_amt / book_amt) if book_amt else 0.0
    over = sum(r["oversell"] for r in srows)
    if diff_amt == 0: return "无差异", rate, over
    if abs(rate) >= IMP_HIGH or over >= IMP_HIGH_SKU: return "高影响", rate, over
    if abs(rate) >= IMP_MID or over >= IMP_MID_SKU: return "中影响", rate, over
    return "低影响", rate, over

STATS_STORE = []
for i, (sid, sname, prov, city, dist, area, factor, dpct) in enumerate(STORES):
    srows = [r for r in ROWS if r["sid"] == sid]
    grade, rate, over = impact_of(srows)
    top = max(CAUSES, key=lambda c: abs(sum((r["cause_amt"].get(c, D("0.00")) for r in srows))))
    top_amt = money(sum((r["cause_amt"].get(top, D("0.00")) for r in srows)))
    # 处置建议（literal，与结论分档一致）
    diff_amt = money(sum((r["diff_amt"] for r in srows), D("0.00")))
    unclosed_n = sum(1 for r in srows if r["resid_qty"] != 0)
    g1 = sum(1 for r in srows if r["grade"] == "一级差异")
    if grade == "高影响":
        sug = (f"专项整改：差异金额{float(diff_amt):,.2f}元、一级差异{g1}个SKU、超卖风险{over}个SKU，"
               f"主导归因为{top}（{float(top_amt):,.2f}元）；由门店店长牵头48小时内完成账实盘点复核与ERP冲正，"
               f"72小时内提交整改报告并复核线上锁单。")
        owner, ddl = "门店店长+库存核对专员", "48小时内冲正、72小时内整改报告"
    elif grade == "中影响":
        sug = (f"预警调整：差异金额{float(diff_amt):,.2f}元、超卖风险{over}个SKU，主导归因为{top}；"
               f"建议门店运营经理组织专项盘点并核对{top}业务流程，下个核验周期复验。")
        owner, ddl = "门店运营经理", "下个核验周期（30天）"
    elif grade == "低影响":
        sug = (f"常规核验：差异金额{float(diff_amt):,.2f}元未达中影响线，主导归因为{top}；"
               f"建议库存运营专员按归因类型逐项核对并纳入下月例行核验。")
        owner, ddl = "库存运营专员", "下个核验周期（30天）"
    else:
        sug = "核验一致：账面与实盘无差异，保持现行盘点与同步流程，纳入下月例行核验。"
        owner, ddl = "库存运营专员", "下月例行核验"
    STATS_STORE.append(dict(sid=sid, sname=sname, prov=prov, city=city, dist=dist, area=area,
        diff_amt=diff_amt, rate=rate, over=over, grade=grade, top=top, top_amt=top_amt,
        unclosed=unclosed_n, g1=g1, sug=sug, owner=owner, ddl=ddl))
IMPACT_CNT = Counter(s["grade"] for s in STATS_STORE)
print("rows=240 txns=", len(TXNS), "diff_rows=", len(DIFF_ROWS),
      "closed=", len(CLOSED_ROWS), "unclosed=", len(UNCLOSED_ROWS))
print("grades:", dict(GRADE_CNT), "impact:", dict(IMPACT_CNT))
print("cause_qty:", CAUSE_QTY)
print("book=", BOOK_TOT, "phys=", PHYS_TOT, "diff=", DIFF_TOT, "resid=", RESID_AMT)
print("oversell=", sum(r["oversell"] for r in ROWS), oversell_marks)
for s in STATS_STORE:
    print(" ", s["sid"], "rate=", round(s["rate"], 5), "over=", s["over"], "grade=", s["grade"],
          "diff_amt=", float(s["diff_amt"]), "top=", s["top"], "unclosed=", s["unclosed"], "g1=", s["g1"])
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
def crit_match(value,criteria):
    """Excel COUNTIF/S 风格判据：支持 = <> > >= < <= 前缀；数值隐式转换。"""
    if isinstance(criteria,str):
        s = criteria
        for op in ("<>",">=","<=","=",">","<"):
            if s.startswith(op):
                rest = s[len(op):]
                try:
                    thr = float(rest)
                except ValueError:
                    thr = None
                if thr is not None and isinstance(value,(int,float)) and not isinstance(value,bool):
                    v = float(value)
                    return {"=":v==thr,"<>":v!=thr,">":v>thr,">=":v>=thr,"<":v<thr,"<=":v<=thr}[op]
                t = "" if value is None else str(value)
                return {"=":t==rest,"<>":t!=rest,">":t>rest,">=":t>=rest,"<":t<rest,"<=":t<=rest}[op]
        try:
            return float(value) == float(s)
        except (TypeError, ValueError):
            return value == s
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if crit_match(value, criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(crit_match(values[i], criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if crit_match(value, criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(crit_match(values[i], criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xindex(table,row_num,col_num=1):
    rn = int(row_num)
    if isinstance(table,XRange):
        row = table.rows[rn-1]
        return row[int(col_num)-1]
    if isinstance(table,(list,tuple)): return table[rn-1]
    return table
def xmatch(key,rng,match_type=0):
    vals = flatten(rng)
    if int(match_type) == 0:
        for idx,v in enumerate(vals,1):
            if v == key: return idx
        raise ValueError(f"MATCH exact miss: {key!r}")
    raise ValueError("MATCH type unsupported")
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
# 附件01：库存差异核验任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验任务书",f"{ENTITY} · 门店库存差异月度核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）华东门店网络"],["核验对象","上海/杭州/南京8家支持线上下单门店发货的母婴门店"],
 ["SKU范围","30个核心SKU：奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具六类"],["核验期间","2026-10-01至2026-10-31"],
 ["核验基准日","2026-10-31（ERP期末账面与门店实盘盘点同日）"],["核验性质","ERP账面库存与门店实盘库存双口径逐店逐SKU核对"],
 ["输出","门店库存差异核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"核验口径",f"{ENTITY} · 库存差异核验口径",["口径项","规则","说明"],[
 ["账面口径","ERP期末账面库存数量（2026-10-31）","含已发生未同步业务的账面数"],
 ["实盘口径","门店实盘盘点可售在位数量（2026-10-31）","残损隔离品与未上架退货不计入"],
 ["线上锁单","已锁定待发货的线上订单占用数量","实盘可售=实盘−锁单，下限为0"],
 ["差异数量","差异数量=账面数量−实盘数量","正值=账面虚增、负值=账面虚减"],
 ["差异金额","差异金额=差异数量×成本单价","单位元，Decimal+ROUND_HALF_UP保留2位"],
 ["差异率","差异率=差异数量÷账面数量","保留6位小数；分级取绝对值"],
 ["归因合计","五类归因数量合计应等于差异数量","不闭合部分=账务差错残差，单独列示"],
 ["实盘可售率","Σmax(实盘−锁单,0)×单价÷Σ实盘×单价","金额加权口径"],
 ["账面可售率","Σmax(账面−锁单,0)×单价÷Σ账面×单价","金额加权口径，与实盘可售率对比评估虚增"],
 ["勾稽要求","分项合计=合计；归因流水按店×SKU×类型汇总=明细归因列","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"分级与归因标准",f"{ENTITY} · 差异分级与归因规则",["项目","阈值/规则","判定说明"],[
 ["一级差异","|差异率|≥5%","重大差异，优先核查"],
 ["二级差异","|差异率|≥2%且<5%","一般差异"],
 ["三级差异","0<|差异率|<2%","轻微差异"],
 ["无差异","差异数量=0","账实一致"],
 ["高影响","|店级差异率|≥3% 或 超卖SKU≥3","可售率影响分级最高档"],
 ["中影响","|店级差异率|≥1% 或 超卖SKU≥1","可售率影响分级中间档"],
 ["低影响","0<|店级差异率|<1% 且 超卖SKU=0","可售率影响分级低档"],
 ["无差异(店级)","店级差异金额=0","可售率影响分级无差异档"],
 ["超卖SKU","账面可售>0 且 实盘可售=0","线上按账面放量必超卖的SKU"],
 ["销售未扣减","POS成交未同步扣减ERP账面","归因数量正向（账面虚增）"],
 ["退货未上架","退货实物回店未上架可售位，ERP已入账","归因数量正向（账面虚增）"],
 ["调拨未入账","调拨实物已收货上架，ERP未入库","归因数量负向（账面虚减）"],
 ["残损漏报","残损实物已隔离，ERP未报损扣减","归因数量正向（账面虚增）"],
 ["系统同步延迟","业务已发生ERP同步滞后","归因数量正负按实际方向取号"],
 ["归因闭合","五类归因数量合计=差异数量","闭合行；不闭合=账务差错残差"]],
 [20,44,72])
wb.save(os.path.join(ATT,"附件01_库存差异核验任务书与口径规则.xlsx"))

# 附件02：门店与SKU主数据
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店台账",f"{ENTITY} · 华东8家核验门店台账",
 ["门店ID","店名","省份","城市","区域","门店面积㎡","线上下单门店发货","备注"],
 [[s[0],s[1],s[2],s[3],s[4],s[5],"是","2026-10月度库存差异核验覆盖门店"] for s in STORES],
 [10,22,10,10,22,12,16,40],{6:INT})
sheet_table(wb,"SKU主数据",f"{ENTITY} · 30个核心SKU主数据",
 ["SKU编码","SKU名称","类别","成本单价（元/件）","月均销量（件/月）","规格"],
 [[c,n,cat,price,int(round(base*5))+j,f"第{j%6+1}序位"] for j,(c,n,cat,price,base) in enumerate(SKU_DEFS)],
 [10,34,10,16,16,10],{4:NUM2,5:INT})
sheet_table(wb,"类别汇总",f"{ENTITY} · SKU类别汇总",["类别","SKU数","成本单价区间（元）"],
 [[cat,sum(1 for s in SKU_DEFS if s[2]==cat),f"{min(s[3] for s in SKU_DEFS if s[2]==cat):.2f}~{max(s[3] for s in SKU_DEFS if s[2]==cat):.2f}"] for cat in CATEGORIES],
 [14,10,30])
wb.save(os.path.join(ATT,"附件02_门店与SKU主数据.xlsx"))

# 附件03：ERP账面与实盘盘点快照
wb=openpyxl.Workbook(); wb.remove(wb.active)
snap_rows=[]
for idx, r in enumerate(ROWS):
    snap_rows.append([f'{r["sid"]}|{r["code"]}',r["sid"],r["code"],r["B"],r["P"],r["L"],AUDIT_DATE,AUDITORS[idx//30],"2026-10"])
sheet_table(wb,"盘点快照明细",f"{ENTITY} · 门店×SKU期末账面/实盘/锁单快照（240行）",
 ["核验键","门店ID","SKU编码","账面数量（ERP期末）","实盘数量（盘点）","线上锁单数量","盘点日期","盘点人","核验期间"],
 snap_rows,[16,10,10,16,16,14,12,12,10],{4:INT,5:INT,6:INT,7:"yyyy-mm-dd"},
 ["账面数量=ERP期末账面库存；实盘数量=2026-10-31门店实盘盘点可售在位数；线上锁单=已锁定待发货量；金额与差异由核验报告复算。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 盘点快照口径",["字段","说明"],[
 ["核验键","门店ID|SKU编码 拼接键，与核验报告一致"],
 ["账面数量","ERP系统2026-10-31期末账面库存数量，含已发生未同步业务"],
 ["实盘数量","门店2026-10-31实盘盘点可售在位数量；残损隔离品、未上架退货不计入"],
 ["线上锁单数量","截至2026-10-31已锁定待发货的线上订单占用数量"],
 ["盘点日期","全部门店统一盘点日2026-10-31"],
 ["核验期间","2026-10-01至2026-10-31归因流水归属期间"]],
 [16,110])
wb.save(os.path.join(ATT,"附件03_ERP账面与实盘盘点快照.xlsx"))

# 附件04：库存差异归因业务流水
wb=openpyxl.Workbook(); wb.remove(wb.active)
txn_rows=[[t["id"],t["date"],t["store"],t["sku"],t["cause"],t["docno"],t["qty"],t["dtype"],t["status"]] for t in TXNS]
sheet_table(wb,"归因流水明细",f"{ENTITY} · 库存差异归因业务流水（{len(TXNS)}条）",
 ["流水号","业务日期","门店ID","SKU编码","归因类型","业务单号","差异贡献数量","单据类型","状态说明"],
 txn_rows,[12,12,10,10,14,18,14,14,14],{2:"yyyy-mm-dd",7:INT},
 ["差异贡献数量正值=账面虚增方向、负值=账面虚减方向；同店同SKU同类型合计应等于核验报告归因数量。"])
sheet_table(wb,"归因类型口径",f"{ENTITY} · 五类差异归因口径",["归因类型","方向","含义","单据类型","状态说明"],
 [["销售未扣减","正（账面虚增）","POS成交未同步扣减ERP账面，账面多计","POS小票","待ERP扣减"],
  ["退货未上架","正（账面虚增）","退货实物回店未上架可售位，ERP已入账","退货单","待上架"],
  ["调拨未入账","负（账面虚减）","调拨实物已收货上架，ERP未入库","调拨单","待入账"],
  ["残损漏报","正（账面虚增）","残损实物已隔离，ERP未报损扣减","残损登记单","待报损"],
  ["系统同步延迟","正负按实际","业务已发生ERP同步滞后，方向按业务类型","同步批次","同步中"]],
 [14,16,52,14,14])
wb.save(os.path.join(ATT,"附件04_库存差异归因业务流水.xlsx"))

# 附件05：可售率评估与处置规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"可售率口径",f"{ENTITY} · 可售率评估口径",["指标","公式","说明"],[
 ["实盘可售率","Σmax(实盘−锁单,0)×成本单价 ÷ Σ实盘×成本单价","金额加权，分母为实盘库存金额"],
 ["账面可售率","Σmax(账面−锁单,0)×成本单价 ÷ Σ账面×成本单价","金额加权，分母为账面库存金额"],
 ["可售率差","账面可售率−实盘可售率","正值=账面口径虚增可售率"],
 ["超卖SKU","账面可售数量>0 且 实盘可售数量=0","线上按账面放量必超卖"],
 ["账面虚增敞口","Σmax(差异金额,0)","账面虚增部分，潜在超卖金额"],
 ["账面虚减金额","Σmax(−差异金额,0)","账面漏记部分，线上少卖机会损失"]],
 [16,60,72])
sheet_table(wb,"影响分级矩阵",f"{ENTITY} · 可售率影响分级矩阵",["影响分级","触发条件（满足其一）","处置动作"],[
 ["高影响","|店级差异率|≥3%；或超卖SKU≥3","门店店长牵头48小时内账实盘点复核与ERP冲正"],
 ["中影响","|店级差异率|≥1%；或超卖SKU≥1","门店运营经理组织专项盘点，下周期复验"],
 ["低影响","0<|店级差异率|<1% 且 超卖SKU=0","库存运营专员逐项核对，纳入例行核验"],
 ["无差异","店级差异金额=0","保持现行流程，下月例行核验"]],
 [12,60,60])
sheet_table(wb,"处置建议规则",f"{ENTITY} · 处置建议输出规则",["触发情形","建议方向","责任岗位","时限"],[
 ["高影响-多源差异","逐类归因冲正：先处理一级差异SKU与超卖SKU，再核对其余","门店店长+库存核对专员","48小时内冲正、72小时内整改报告"],
 ["高影响-单一主导","按主导归因类型专项整改（如残损漏报补报损、调拨未入账补入库）","门店店长","72小时内"],
 ["中影响","按归因类型逐项核对业务单据，修正ERP账务","门店运营经理","下个核验周期（30天）"],
 ["低影响","常规核对归因流水与盘点记录","库存运营专员","下个核验周期（30天）"],
 ["无差异","保持现行盘点与同步流程","库存运营专员","下月例行核验"]],
 [24,64,30,30])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["核验行数","8店×30SKU=240行","门店×SKU全覆盖"],
 ["归因流水","五类归因按店×SKU×类型汇总","汇总=明细归因数量列"],
 ["归因闭合","闭合行五类合计=差异数量","不闭合=账务差错残差，单独列示"],
 ["金额勾稽","Σ账面金额−Σ实盘金额=Σ差异金额","勾稽差=0.00元"],
 ["可售率勾稽","店级可售率=明细可售金额汇总÷库存金额汇总","与逐项判定一致"],
 ["影响分级","高/中/低/无互斥","合计=8家门店"],
 ["差异分级","一级/二级/三级/无差异互斥","合计=240行"]],
 [18,44,44])
wb.save(os.path.join(ATT,"附件05_可售率评估与处置规则矩阵.xlsx"))
print("attachments saved")
# ---------- deliverable ----------
N_TXN = len(TXNS)
TXN0 = 306
TXN1 = TXN0 + N_TXN - 1                       # 529
R_STK = "'核验说明'!$A$63:$I$302"             # 门店×SKU盘点快照
R_SKU = "'核验说明'!$A$17:$E$46"              # SKU主数据快照
R_STR = "'核验说明'!$A$51:$G$58"              # 门店主数据快照
R_TQ = f"'核验说明'!$G${TXN0}:$G${TXN1}"       # 归因流水 差异贡献数量
R_TS = f"'核验说明'!$C${TXN0}:$C${TXN1}"       # 归因流水 门店ID
R_TK = f"'核验说明'!$D${TXN0}:$D${TXN1}"       # 归因流水 SKU编码
R_TT = f"'核验说明'!$E${TXN0}:$E${TXN1}"       # 归因流水 归因类型
MDET = "'差异明细复算'"
A_COL = f"{MDET}!$A$4:$A$243"

# 店级聚合（公式期望值）
STORE_AGG = []
for i, (sid, sname, prov, city, dist, area, factor, dpct) in enumerate(STORES):
    srows = [r for r in ROWS if r["sid"] == sid]
    ss = STATS_STORE[i]
    book_t = money(sum((r["book_amt"] for r in srows), D("0.00")))
    phys_t = money(sum((r["phys_amt"] for r in srows), D("0.00")))
    bav_t = money(sum((r["book_avail_amt"] for r in srows), D("0.00")))
    pav_t = money(sum((r["phys_avail_amt"] for r in srows), D("0.00")))
    pav_rate = float(pav_t / phys_t) if phys_t else 0.0
    bav_rate = float(bav_t / book_t) if book_t else 0.0
    gap = bav_rate - pav_rate
    over_n = sum(r["oversell"] for r in srows)
    over_amt = money(sum((r["over_amt"] for r in srows), D("0.00")))
    under_amt = money(sum((r["under_amt"] for r in srows), D("0.00")))
    diff_n = sum(1 for r in srows if r["D"] != 0)
    g1 = sum(1 for r in srows if r["grade"] == "一级差异")
    g2 = sum(1 for r in srows if r["grade"] == "二级差异")
    g3 = sum(1 for r in srows if r["grade"] == "三级差异")
    unc = sum(1 for r in srows if r["resid_qty"] != 0)
    concl = (f"实盘可售率{pav_rate*100:.2f}%（账面口径{bav_rate*100:.2f}%，虚增{gap*100:.2f}pct）；"
             f"超卖风险{over_n}个SKU、账面虚增敞口{float(over_amt):,.2f}元、账面虚减{float(under_amt):,.2f}元；"
             f"差异{diff_n}个SKU（一级{g1}/二级{g2}/三级{g3}），归因不闭合{unc}个待核实。")
    STORE_AGG.append(dict(sid=sid, sname=sname, book_t=book_t, phys_t=phys_t,
        bav_t=bav_t, pav_t=pav_t, pav_rate=pav_rate, bav_rate=bav_rate, gap=gap,
        over_n=over_n, over_amt=over_amt, under_amt=under_amt,
        diff_n=diff_n, g1=g1, g2=g2, g3=g3, unc=unc, concl=concl, ss=ss))
# 主导归因金额必须为正（INDEX/MATCH 语义前提）
for i, ag in enumerate(STORE_AGG):
    srows = [r for r in ROWS if r["sid"] == ag["sid"]]
    mx = max(sum((r["cause_amt"].get(c, D("0.00")) for r in srows)) for c in CAUSES)
    assert mx > 0, (ag["sid"], mx)

# ===== 核验结论总览 =====
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验结论总览"
ws.cell(1,1,f"{ENTITY} · 门店库存差异核验报告（2026-10华东8店×30SKU）").font = TF; ws.merge_cells("A1:C1")
params=[
 (3,"核验基准日",AUDIT_DATE,"yyyy-mm-dd"),(4,"核验期间起",PERIOD_S,"yyyy-mm-dd"),(5,"核验期间止",PERIOD_E,"yyyy-mm-dd"),
 (6,"核验门店数",8,INT),(7,"核验SKU数",30,INT),
 (8,"一级差异界",GRADE1,PCT6),(9,"二级差异界",GRADE2,PCT6),
 (10,"高影响率界",IMP_HIGH,PCT6),(11,"中影响率界",IMP_MID,PCT6),
 (12,"高影响超卖SKU界",IMP_HIGH_SKU,INT),(13,"中影响超卖SKU界",IMP_MID_SKU,INT),
 (14,"账面口径","ERP期末账面库存@2026-10-31",None),(15,"实盘口径","门店实盘盘点可售在位@2026-10-31",None),
 (16,"差异方向","差异数量=账面−实盘；正=账面虚增、负=账面虚减",None),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,19,j,h,bold=True,fill=HDR)
DET="'差异明细复算'"; JD="'门店逐项判定'"; EV="'可售率影响评估'"
ov=[
 ("账面库存金额合计",(f"=SUM({DET}!$J$4:$J$243)",float(BOOK_TOT)),NUM2,"明细账面金额列"),
 ("实盘库存金额合计",(f"=SUM({DET}!$K$4:$K$243)",float(PHYS_TOT)),NUM2,"明细实盘金额列"),
 ("差异金额合计",(f"=SUM({DET}!$I$4:$I$243)",float(DIFF_TOT)),NUM2,"明细差异金额列"),
 ("综合差异率",(f"=IF(B20=0,0,B22/B20)",float(DIFF_TOT/BOOK_TOT)),PCT6,"差异金额÷账面金额"),
 ("差异SKU行数",(f'=COUNTIF({DET}!$H$4:$H$243,"<>0")',len(DIFF_ROWS)),INT,"差异数量≠0"),
 ("一级差异SKU数",(f'=COUNTIF({DET}!$AA$4:$AA$243,"一级差异")',GRADE_CNT["一级差异"]),INT,"|差异率|≥5%"),
 ("二级差异SKU数",(f'=COUNTIF({DET}!$AA$4:$AA$243,"二级差异")',GRADE_CNT["二级差异"]),INT,"|差异率|≥2%"),
 ("三级差异SKU数",(f'=COUNTIF({DET}!$AA$4:$AA$243,"三级差异")',GRADE_CNT["三级差异"]),INT,"轻微差异"),
 ("无差异SKU数",(f'=COUNTIF({DET}!$AA$4:$AA$243,"无差异")',GRADE_CNT["无差异"]),INT,"差异数量=0"),
 ("归因闭合行数",(f'=COUNTIF({DET}!$Z$4:$Z$243,"归因闭合")',240-len(UNCLOSED_ROWS)),INT,"五类归因合计=差异数量"),
 ("归因不闭合行数",(f'=COUNTIF({DET}!$Z$4:$Z$243,"归因不闭合")',len(UNCLOSED_ROWS)),INT,"存在账务差错残差"),
 ("未归因差异金额合计",(f"=SUM({DET}!$Y$4:$Y$243)",float(RESID_AMT)),NUM2,"归因差异金额列合计"),
 ("销售未扣减归因金额",(f"=SUM({DET}!$R$4:$R$243)",float(CAUSE_AMT["销售未扣减"])),NUM2,"正=账面虚增贡献"),
 ("退货未上架归因金额",(f"=SUM({DET}!$S$4:$S$243)",float(CAUSE_AMT["退货未上架"])),NUM2,"正=账面虚增贡献"),
 ("调拨未入账归因金额",(f"=SUM({DET}!$T$4:$T$243)",float(CAUSE_AMT["调拨未入账"])),NUM2,"负=账面虚减贡献"),
 ("残损漏报归因金额",(f"=SUM({DET}!$U$4:$U$243)",float(CAUSE_AMT["残损漏报"])),NUM2,"正=账面虚增贡献"),
 ("系统同步延迟归因金额",(f"=SUM({DET}!$V$4:$V$243)",float(CAUSE_AMT["系统同步延迟"])),NUM2,"正负按实际"),
 ("归因金额勾稽差",(f"=ROUND(SUM({DET}!R4:R243,{DET}!S4:S243,{DET}!T4:T243,{DET}!U4:U243,{DET}!V4:V243,{DET}!Y4:Y243)-SUM({DET}!I4:I243),2)",0.0),NUM2,"五类归因+残差-差异金额"),
 ("高影响门店数",(f'=COUNTIF({EV}!$M$4:$M$11,"高影响")',IMPACT_CNT["高影响"]),INT,"可售率影响分级"),
 ("中影响门店数",(f'=COUNTIF({EV}!$M$4:$M$11,"中影响")',IMPACT_CNT["中影响"]),INT,""),
 ("低影响门店数",(f'=COUNTIF({EV}!$M$4:$M$11,"低影响")',IMPACT_CNT["低影响"]),INT,""),
 ("无差异门店数",(f'=COUNTIF({EV}!$M$4:$M$11,"无差异")',IMPACT_CNT["无差异"]),INT,""),
 ("超卖SKU总数",(f"=SUM({EV}!$J$4:$J$11)",sum(rw["oversell"] for rw in ROWS)),INT,"账面可售大于0且实盘可售=0"),
 ("实盘可售率均值",(f"=AVERAGE({EV}!$E$4:$E$11)",float(sum(a["pav_rate"] for a in STORE_AGG))/8),PCT6,"金额加权口径店级均值"),
 ("账面可售率均值",(f"=AVERAGE({EV}!$H$4:$H$11)",float(sum(a["bav_rate"] for a in STORE_AGG))/8),PCT6,""),
 ("可售率差均值",(f"=AVERAGE({EV}!$I$4:$I$11)",float(sum(a["gap"] for a in STORE_AGG))/8),PCT6,"账面-实盘"),
]
for i,(label,(formula,expected),fmt,note) in enumerate(ov,start=20):
    put(ws,i,1,label,bold=True); put(ws,i,2,(formula,expected),fmt=fmt); put(ws,i,3,note)
ws.column_dimensions["A"].width=24; ws.column_dimensions["B"].width=18; ws.column_dimensions["C"].width=64
wrap_all(ws,1)

# ===== 差异明细复算 =====
ws2=wb.create_sheet("差异明细复算")
ws2.cell(1,1,f"{ENTITY} · 门店×SKU库存差异明细复算（240行）").font=TF; ws2.merge_cells("A1:AH1")
det_h=["门店ID","SKU编码","类别","成本单价（元/件）","账面数量","实盘数量","线上锁单数量","差异数量","差异金额（元）","账面金额（元）","实盘金额（元）","差异率","销售未扣减数量","退货未上架数量","调拨未入账数量","残损漏报数量","系统同步延迟数量","销售未扣减金额（元）","退货未上架金额（元）","调拨未入账金额（元）","残损漏报金额（元）","系统同步延迟金额（元）","归因合计数量","归因差异数量","归因差异金额（元）","归因状态","差异分级","账面可售数量","实盘可售数量","超卖标记","账面可售金额（元）","实盘可售金额（元）","账面虚增金额（元）","账面虚减金额（元）"]
for j,h in enumerate(det_h,1): put(ws2,3,j,h,bold=True,fill=HDR)
ws2.row_dimensions[3].height=34
det_fmt={4:NUM2,9:NUM2,10:NUM2,11:NUM2,12:PCT6,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,25:NUM2,31:NUM2,32:NUM2,33:NUM2,34:NUM2}
OV="'核验结论总览'"
for i,rw in enumerate(ROWS):
    r=4+i; key=f'{rw["sid"]}|{rw["code"]}'
    put(ws2,r,1,rw["sid"]); put(ws2,r,2,rw["code"])
    put(ws2,r,3,(f"=VLOOKUP($B{r},{R_SKU},3,FALSE)",rw["cat"]))
    put(ws2,r,4,(f"=VLOOKUP($B{r},{R_SKU},4,FALSE)",float(rw["price"])),fmt=NUM2)
    put(ws2,r,5,(f'=VLOOKUP("{key}",{R_STK},4,FALSE)',rw["B"]),fmt=INT)
    put(ws2,r,6,(f'=VLOOKUP("{key}",{R_STK},5,FALSE)',rw["P"]),fmt=INT)
    put(ws2,r,7,(f'=VLOOKUP("{key}",{R_STK},6,FALSE)',rw["L"]),fmt=INT)
    put(ws2,r,8,(f"=E{r}-F{r}",rw["D"]),fmt=INT)
    put(ws2,r,9,(f"=H{r}*D{r}",f2(rw["diff_amt"])),fmt=NUM2)
    put(ws2,r,10,(f"=E{r}*D{r}",f2(rw["book_amt"])),fmt=NUM2)
    put(ws2,r,11,(f"=F{r}*D{r}",f2(rw["phys_amt"])),fmt=NUM2)
    put(ws2,r,12,(f"=IF(E{r}=0,0,H{r}/E{r})",rw["rate"]),fmt=PCT6)
    for k,cname in enumerate(CAUSES):
        put(ws2,r,13+k,(f'=SUMIFS({R_TQ},{R_TS},$A{r},{R_TK},$B{r},{R_TT},"{cname}")',rw["causes"].get(cname,0)),fmt=INT)
    for k,cname in enumerate(CAUSES):
        qc=get_column_letter(13+k)
        put(ws2,r,18+k,(f"={qc}{r}*D{r}",f2(rw["cause_amt"].get(cname,D('0.00')))),fmt=NUM2)
    put(ws2,r,23,(f"=SUM(M{r}:Q{r})",rw["cause_qty_sum"]),fmt=INT)
    put(ws2,r,24,(f"=H{r}-W{r}",rw["resid_qty"]),fmt=INT)
    put(ws2,r,25,(f"=X{r}*D{r}",f2(rw["resid_amt"])),fmt=NUM2)
    put(ws2,r,26,(f'=IF(ABS(X{r})<0.005,"归因闭合","归因不闭合")',"归因闭合" if rw["resid_qty"]==0 else "归因不闭合"))
    put(ws2,r,27,(f'=IF(H{r}=0,"无差异",IF(ABS(L{r})>={OV}!$B$8,"一级差异",IF(ABS(L{r})>={OV}!$B$9,"二级差异","三级差异")))',rw["grade"]))
    put(ws2,r,28,(f"=MAX(E{r}-G{r},0)",rw["book_avail"]),fmt=INT)
    put(ws2,r,29,(f"=MAX(F{r}-G{r},0)",rw["phys_avail"]),fmt=INT)
    put(ws2,r,30,(f"=IF(AND(AB{r}>0,AC{r}=0),1,0)",rw["oversell"]),fmt=INT)
    put(ws2,r,31,(f"=AB{r}*D{r}",f2(rw["book_avail_amt"])),fmt=NUM2)
    put(ws2,r,32,(f"=AC{r}*D{r}",f2(rw["phys_avail_amt"])),fmt=NUM2)
    put(ws2,r,33,(f"=IF(H{r}>0,I{r},0)",f2(rw["over_amt"])),fmt=NUM2)
    put(ws2,r,34,(f"=IF(H{r}<0,-I{r},0)",f2(rw["under_amt"])),fmt=NUM2)
def rs(fn): return float(money(sum((fn(rw) for rw in ROWS),D("0.00"))))
tot_specs=[(8,sum(rw["D"] for rw in ROWS),INT),(9,rs(lambda rw:rw["diff_amt"]),NUM2),
 (10,float(BOOK_TOT),NUM2),(11,float(PHYS_TOT),NUM2)]
for k in range(5):
    cname=CAUSES[k]
    tot_specs.append((18+k,rs(lambda rw,c=cname:rw["cause_amt"].get(c,D("0.00"))),NUM2))
tot_specs+=[(23,sum(rw["cause_qty_sum"] for rw in ROWS),INT),(24,sum(rw["resid_qty"] for rw in ROWS),INT),
 (25,float(RESID_AMT),NUM2),(31,rs(lambda rw:rw["book_avail_amt"]),NUM2),
 (32,rs(lambda rw:rw["phys_avail_amt"]),NUM2),(33,rs(lambda rw:rw["over_amt"]),NUM2),
 (34,rs(lambda rw:rw["under_amt"]),NUM2)]
put(ws2,245,1,"合计",bold=True)
for col,exp,fmt in tot_specs:
    Lc=get_column_letter(col)
    put(ws2,245,col,(f"=SUM({Lc}4:{Lc}243)",exp),fmt=fmt)
put(ws2,247,1,"勾稽校验",bold=True)
det_checks=[
 ("明细行数",f"=COUNTA({DET}!$A$4:$A$243)",240,INT,"门店×SKU全覆盖"),
 ("差异SKU行数",f'=COUNTIF({DET}!$H$4:$H$243,"<>0")',len(DIFF_ROWS),INT,"差异数量不等于0"),
 ("一级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"一级差异")',GRADE_CNT["一级差异"],INT,"差异率绝对值≥5%"),
 ("二级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"二级差异")',GRADE_CNT["二级差异"],INT,"差异率绝对值≥2%"),
 ("三级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"三级差异")',GRADE_CNT["三级差异"],INT,"0至2pct差异率"),
 ("无差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"无差异")',GRADE_CNT["无差异"],INT,"差异数量=0"),
 ("归因闭合行数",f'=COUNTIF({DET}!$Z$4:$Z$243,"归因闭合")',240-len(UNCLOSED_ROWS),INT,"五类合计=差异数量"),
 ("归因不闭合行数",f'=COUNTIF({DET}!$Z$4:$Z$243,"归因不闭合")',len(UNCLOSED_ROWS),INT,"账务差错残差"),
 ("金额勾稽差",f"=ROUND(SUM({DET}!J4:J243)-SUM({DET}!K4:K243)-SUM({DET}!I4:I243),2)",0.0,NUM2,"账面-实盘-差异=0"),
 ("归因数量勾稽差",f"=SUM({DET}!W4:W243)+SUM({DET}!X4:X243)-SUM({DET}!H4:H243)",0,INT,"归因合计+残差=差异数量"),
 ("归因金额勾稽差",f"=ROUND(SUM({DET}!R4:R243,{DET}!S4:S243,{DET}!T4:T243,{DET}!U4:U243,{DET}!V4:V243,{DET}!Y4:Y243)-SUM({DET}!I4:I243),2)",0.0,NUM2,"五类归因+残差=差异金额"),
]
for k2,(label,formula,expected,fmt,note) in enumerate(det_checks,start=248):
    put(ws2,k2,1,label,bold=True); put(ws2,k2,2,(formula,expected),fmt=fmt); put(ws2,k2,3,note)
autowidth(ws2,[10,10,8,12,10,10,12,10,12,12,12,9,10,10,10,10,12,12,12,12,12,12,10,10,12,10,10,10,10,10,8,12,12,12,12])
wrap_all(ws2,1); ws2.freeze_panes="D4"
# ===== 门店逐项判定 =====
ws3=wb.create_sheet("门店逐项判定")
ws3.cell(1,1,f"{ENTITY} · 门店库存差异逐项判定（8店）").font=TF; ws3.merge_cells("A1:Q1")
jd_h=["门店ID","店名","账面金额合计（元）","实盘金额合计（元）","差异金额合计（元）","综合差异率","差异SKU数","一级差异SKU数","二级差异SKU数","三级差异SKU数","归因不闭合SKU数","账面虚增金额（元）","账面虚减金额（元）","主导归因原因","处置建议","责任岗位","时限"]
for j,h in enumerate(jd_h,1): put(ws3,3,j,h,bold=True,fill=HDR)
ws3.row_dimensions[3].height=32
jd_fmt={3:NUM2,4:NUM2,5:NUM2,6:PCT6,7:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2,13:NUM2}
for i,ag in enumerate(STORE_AGG):
    r=4+i; ss=ag["ss"]; sid=ag["sid"]
    put(ws3,r,1,sid)
    put(ws3,r,2,(f"=VLOOKUP($A{r},{R_STR},2,FALSE)",ss["sname"]))
    put(ws3,r,3,(f"=SUMIFS({DET}!$J$4:$J$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["book_t"])),fmt=NUM2)
    put(ws3,r,4,(f"=SUMIFS({DET}!$K$4:$K$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["phys_t"])),fmt=NUM2)
    put(ws3,r,5,(f"=SUMIFS({DET}!$I$4:$I$243,{DET}!$A$4:$A$243,$A{r})",f2(ss["diff_amt"])),fmt=NUM2)
    put(ws3,r,6,(f"=IF(C{r}=0,0,E{r}/C{r})",ss["rate"]),fmt=PCT6)
    put(ws3,r,7,(f"=COUNTIFS({DET}!$A$4:$A$243,$A{r},{DET}!$H$4:$H$243,\"<>0\")",ag["diff_n"]),fmt=INT)
    put(ws3,r,8,(f"=COUNTIFS({DET}!$A$4:$A$243,$A{r},{DET}!$AA$4:$AA$243,\"一级差异\")",ag["g1"]),fmt=INT)
    put(ws3,r,9,(f"=COUNTIFS({DET}!$A$4:$A$243,$A{r},{DET}!$AA$4:$AA$243,\"二级差异\")",ag["g2"]),fmt=INT)
    put(ws3,r,10,(f"=COUNTIFS({DET}!$A$4:$A$243,$A{r},{DET}!$AA$4:$AA$243,\"三级差异\")",ag["g3"]),fmt=INT)
    put(ws3,r,11,(f"=COUNTIFS({DET}!$A$4:$A$243,$A{r},{DET}!$Z$4:$Z$243,\"归因不闭合\")",ag["unc"]),fmt=INT)
    put(ws3,r,12,(f"=SUMIFS({DET}!$AG$4:$AG$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["over_amt"])),fmt=NUM2)
    put(ws3,r,13,(f"=SUMIFS({DET}!$AH$4:$AH$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["under_amt"])),fmt=NUM2)
    mcol=get_column_letter(2+i)
    put(ws3,r,14,(f"=INDEX('原因归因分析'!$A$22:$A$26,MATCH(MAX('原因归因分析'!${mcol}$22:${mcol}$26),'原因归因分析'!${mcol}$22:${mcol}$26,0))",ss["top"]))
    put(ws3,r,15,ss["sug"]); put(ws3,r,16,ss["owner"]); put(ws3,r,17,ss["ddl"])
autowidth(ws3,[10,20,14,14,14,10,9,10,10,10,11,14,14,12,50,18,22])
wrap_all(ws3,1); ws3.freeze_panes="C4"

# ===== 原因归因分析 =====
ws4=wb.create_sheet("原因归因分析")
ws4.cell(1,1,f"{ENTITY} · 差异归因分析（数量与金额矩阵）").font=TF; ws4.merge_cells("A1:J1")
mat_h=["归因原因"]+[s[0] for s in STORES]+["合计"]
for j,h in enumerate(mat_h,1): put(ws4,3,j,h,bold=True,fill=HDR)
for k,cname in enumerate(CAUSES):
    r=4+k; qcol=get_column_letter(13+k)
    put(ws4,r,1,cname)
    for i in range(8):
        srows=[rw for rw in ROWS if rw["sid"]==STORES[i][0]]
        q=sum(rw["causes"].get(cname,0) for rw in srows)
        put(ws4,r,2+i,(f"=SUMIFS({DET}!${qcol}$4:${qcol}$243,{DET}!$A$4:$A$243,{get_column_letter(2+i)}$3)",q),fmt=INT)
    put(ws4,r,10,(f"=SUM(B{r}:I{r})",CAUSE_QTY[cname]),fmt=INT)
put(ws4,9,1,"合计",bold=True)
for i in range(8):
    srows=[rw for rw in ROWS if rw["sid"]==STORES[i][0]]
    tq=sum(sum(rw["causes"].values()) for rw in srows)
    Lc=get_column_letter(2+i)
    put(ws4,9,2+i,(f"=SUM({Lc}4:{Lc}8)",tq),fmt=INT)
put(ws4,9,10,(f"=SUM(J4:J8)",sum(CAUSE_QTY.values())),fmt=INT)
put(ws4,11,1,"归因金额矩阵（元，正=账面虚增贡献、负=账面虚减贡献）",bold=True); ws4.merge_cells("A11:J11")
for j,h in enumerate(mat_h,1): put(ws4,12,j,h,bold=True,fill=HDR)
for k,cname in enumerate(CAUSES):
    r=13+k; acol=get_column_letter(18+k)
    put(ws4,r,1,cname)
    for i in range(8):
        srows=[rw for rw in ROWS if rw["sid"]==STORES[i][0]]
        a=money(sum((rw["cause_amt"].get(cname,D("0.00")) for rw in srows),D("0.00")))
        put(ws4,r,2+i,(f"=SUMIFS({DET}!${acol}$4:${acol}$243,{DET}!$A$4:$A$243,{get_column_letter(2+i)}$12)",f2(a)),fmt=NUM2)
    put(ws4,r,10,(f"=SUM(B{r}:I{r})",float(CAUSE_AMT[cname])),fmt=NUM2)
put(ws4,18,1,"合计",bold=True)
for i in range(8):
    srows=[rw for rw in ROWS if rw["sid"]==STORES[i][0]]
    ta=money(sum((rw["cause_amt"].get(c,D("0.00")) for rw in srows for c in CAUSES),D("0.00")))
    Lc=get_column_letter(2+i)
    put(ws4,18,2+i,(f"=SUM({Lc}13:{Lc}17)",f2(ta)),fmt=NUM2)
put(ws4,18,10,(f"=SUM(J13:J17)",float(sum(CAUSE_AMT.values()))),fmt=NUM2)
put(ws4,20,1,"归因绝对金额矩阵（元，主导归因判定依据）",bold=True); ws4.merge_cells("A20:J20")
for j,h in enumerate(mat_h,1): put(ws4,21,j,h,bold=True,fill=HDR)
for k,cname in enumerate(CAUSES):
    r=22+k; acol=get_column_letter(18+k)
    put(ws4,r,1,cname)
    for i in range(8):
        srows=[rw for rw in ROWS if rw["sid"]==STORES[i][0]]
        a=money(sum((rw["cause_amt"].get(cname,D("0.00")) for rw in srows),D("0.00")))
        put(ws4,r,2+i,(f"=ABS(SUMIFS({DET}!${acol}$4:${acol}$243,{DET}!$A$4:$A$243,{get_column_letter(2+i)}$21))",f2(abs(a))),fmt=NUM2)
    tot_abs=money(sum((abs(money(sum((rw["cause_amt"].get(cname,D("0.00")) for rw in [x for x in ROWS if x["sid"]==STORES[i2][0]]),D("0.00")))) for i2 in range(8)),D("0.00")))
    put(ws4,r,10,(f"=SUM(B{r}:I{r})",f2(tot_abs)),fmt=NUM2)
put(ws4,28,1,"归因覆盖统计（按SKU行）",bold=True); ws4.merge_cells("A28:D28")
for j,h in enumerate(["归因原因","覆盖SKU数","归因数量合计","方向说明"],1): put(ws4,29,j,h,bold=True,fill=HDR)
for k,cname in enumerate(CAUSES):
    qcol=get_column_letter(13+k); r=30+k
    put(ws4,r,1,cname)
    cov=sum(1 for rw in ROWS if rw["causes"].get(cname,0)!=0)
    put(ws4,r,2,(f"=COUNTIF({DET}!${qcol}$4:${qcol}$243,\"<>0\")",cov),fmt=INT)
    put(ws4,r,3,(f"=SUM({DET}!${qcol}$4:${qcol}$243)",CAUSE_QTY[cname]),fmt=INT)
    put(ws4,r,4,"正向=账面虚增" if CAUSE_DIR[cname]==1 else ("负向=账面虚减" if CAUSE_DIR[cname]==-1 else "正负按实际"))
put(ws4,35,1,"归因差异残差合计（数量）",bold=True)
put(ws4,35,2,(f"=SUM({DET}!$X$4:$X$243)",sum(rw["resid_qty"] for rw in ROWS)),fmt=INT)
put(ws4,35,3,"不闭合行残差=账务差错")
put(ws4,36,1,"归因差异残差合计（金额）",bold=True)
put(ws4,36,2,(f"=SUM({DET}!$Y$4:$Y$243)",float(RESID_AMT)),fmt=NUM2)
autowidth(ws4,[14,10,10,10,10,10,10,10,10,12,60,10,10,10,10,10,10,10,10,12,60,12,12,12,12,12,12,12,12,10,12,10])
wrap_all(ws4,1); ws4.freeze_panes="B4"

# ===== 可售率影响评估 =====
ws5=wb.create_sheet("可售率影响评估")
ws5.cell(1,1,f"{ENTITY} · 可售率影响评估（8店）").font=TF; ws5.merge_cells("A1:N1")
ev_h=["门店ID","店名","实盘金额（元）","实盘可售金额（元）","实盘可售率","账面金额（元）","账面可售金额（元）","账面可售率","可售率差","超卖SKU数","账面虚增金额（元）","账面虚减金额（元）","影响分级","可售结论"]
for j,h in enumerate(ev_h,1): put(ws5,3,j,h,bold=True,fill=HDR)
ws5.row_dimensions[3].height=32
ev_fmt={3:NUM2,4:NUM2,5:PCT6,6:NUM2,7:NUM2,8:PCT6,9:PCT6,10:INT,11:NUM2,12:NUM2}
for i,ag in enumerate(STORE_AGG):
    r=4+i; ss=ag["ss"]; sid=ag["sid"]
    put(ws5,r,1,sid)
    put(ws5,r,2,(f"=VLOOKUP($A{r},{R_STR},2,FALSE)",ss["sname"]))
    put(ws5,r,3,(f"=SUMIFS({DET}!$K$4:$K$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["phys_t"])),fmt=NUM2)
    put(ws5,r,4,(f"=SUMIFS({DET}!$AF$4:$AF$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["pav_t"])),fmt=NUM2)
    put(ws5,r,5,(f"=IF(C{r}=0,0,D{r}/C{r})",ag["pav_rate"]),fmt=PCT6)
    put(ws5,r,6,(f"=SUMIFS({DET}!$J$4:$J$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["book_t"])),fmt=NUM2)
    put(ws5,r,7,(f"=SUMIFS({DET}!$AE$4:$AE$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["bav_t"])),fmt=NUM2)
    put(ws5,r,8,(f"=IF(F{r}=0,0,G{r}/F{r})",ag["bav_rate"]),fmt=PCT6)
    put(ws5,r,9,(f"=H{r}-E{r}",ag["gap"]),fmt=PCT6)
    put(ws5,r,10,(f"=SUMIFS({DET}!$AD$4:$AD$243,{DET}!$A$4:$A$243,$A{r})",ag["over_n"]),fmt=INT)
    put(ws5,r,11,(f"=SUMIFS({DET}!$AG$4:$AG$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["over_amt"])),fmt=NUM2)
    put(ws5,r,12,(f"=SUMIFS({DET}!$AH$4:$AH$243,{DET}!$A$4:$A$243,$A{r})",f2(ag["under_amt"])),fmt=NUM2)
    m_f=(f"=IF(OR(ABS({JD}!E{r}/{JD}!C{r})>={OV}!$B$10,J{r}>={OV}!$B$12),\"高影响\","
         f"IF(OR(ABS({JD}!E{r}/{JD}!C{r})>={OV}!$B$11,J{r}>={OV}!$B$13),\"中影响\","
         f"IF({JD}!E{r}<>0,\"低影响\",\"无差异\")))")
    put(ws5,r,13,(m_f,ss["grade"]))
    put(ws5,r,14,ag["concl"])
autowidth(ws5,[10,20,13,13,10,13,13,10,10,9,13,13,9,60])
wrap_all(ws5,1); ws5.freeze_panes="C4"
# ===== 处置建议清单 =====
ws6=wb.create_sheet("处置建议清单")
ws6.cell(1,1,f"{ENTITY} · 门店库存差异处置建议清单（8店）").font=TF; ws6.merge_cells("A1:I1")
rec_h=["门店ID","店名","影响分级","主导归因原因","超卖SKU数","差异金额合计（元）","调整建议","责任岗位","时限"]
for j,h in enumerate(rec_h,1): put(ws6,3,j,h,bold=True,fill=HDR)
ws6.row_dimensions[3].height=32
rec_fmt={6:NUM2}
for i,ag in enumerate(STORE_AGG):
    r=4+i; ss=ag["ss"]
    put(ws6,r,1,(f"={JD}!A{r}",ag["sid"]))
    put(ws6,r,2,(f"={JD}!B{r}",ss["sname"]))
    put(ws6,r,3,(f"={EV}!M{r}",ss["grade"]))
    put(ws6,r,4,(f"={JD}!N{r}",ss["top"]))
    put(ws6,r,5,(f"={EV}!J{r}",ag["over_n"]),fmt=INT)
    put(ws6,r,6,(f"={JD}!E{r}",f2(ss["diff_amt"])),fmt=NUM2)
    put(ws6,r,7,(f"={JD}!O{r}",ss["sug"]))
    put(ws6,r,8,(f"={JD}!P{r}",ss["owner"]))
    put(ws6,r,9,(f"={JD}!Q{r}",ss["ddl"]))
autowidth(ws6,[10,20,9,12,9,14,60,18,22]); wrap_all(ws6,1); ws6.freeze_panes="C4"

# ===== 统计与核验 =====
ws7=wb.create_sheet("统计与核验")
ws7.cell(1,1,f"{ENTITY} · 统计与核验勾稽").font=TF; ws7.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws7,3,j,h,bold=True,fill=HDR)
chk=[
 ("门店×SKU核验行数",f"=COUNTA({DET}!$A$4:$A$243)",240,"8店×30SKU全覆盖"),
 ("盘点快照行数",f"=COUNTA('核验说明'!$A$63:$A$302)",240,"与明细行数一致"),
 ("归因流水条数",f"=COUNTA('核验说明'!$A$306:$A$529)",N_TXN,"五类归因业务流水"),
 ("门店判定行数",f"=COUNTA({JD}!$A$4:$A$11)",8,"8家门店"),
 ("差异SKU行数",f'=COUNTIF({DET}!$H$4:$H$243,"<>0")',len(DIFF_ROWS),"差异数量不等于0"),
 ("一级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"一级差异")',GRADE_CNT["一级差异"],"|差异率|≥5%"),
 ("二级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"二级差异")',GRADE_CNT["二级差异"],"|差异率|≥2%"),
 ("三级差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"三级差异")',GRADE_CNT["三级差异"],"0至2pct"),
 ("无差异行数",f'=COUNTIF({DET}!$AA$4:$AA$243,"无差异")',GRADE_CNT["无差异"],"差异数量=0"),
 ("归因闭合行数",f'=COUNTIF({DET}!$Z$4:$Z$243,"归因闭合")',240-len(UNCLOSED_ROWS),"五类合计=差异数量"),
 ("归因不闭合行数",f'=COUNTIF({DET}!$Z$4:$Z$243,"归因不闭合")',len(UNCLOSED_ROWS),"账务差错残差"),
 ("未归因差异数量合计",f"=SUM({DET}!$X$4:$X$243)",sum(rw["resid_qty"] for rw in ROWS),"残差数量合计"),
 ("未归因差异金额合计",f"=SUM({DET}!$Y$4:$Y$243)",float(RESID_AMT),"残差金额合计"),
 ("影响分级覆盖数",f'=COUNTIF({EV}!$M$4:$M$11,"高影响")+COUNTIF({EV}!$M$4:$M$11,"中影响")+COUNTIF({EV}!$M$4:$M$11,"低影响")+COUNTIF({EV}!$M$4:$M$11,"无差异")',8,"四档互斥合计=8店"),
 ("金额勾稽差",f"=ROUND(SUM({DET}!J4:J243)-SUM({DET}!K4:K243)-SUM({DET}!I4:I243),2)",0.0,"账面-实盘-差异=0"),
 ("归因数量勾稽差",f"=SUM({DET}!W4:W243)+SUM({DET}!X4:X243)-SUM({DET}!H4:H243)",0,"归因合计+残差=差异数量"),
 ("归因金额勾稽差",f"=ROUND(SUM({DET}!R4:R243,{DET}!S4:S243,{DET}!T4:T243,{DET}!U4:U243,{DET}!V4:V243,{DET}!Y4:Y243)-SUM({DET}!I4:I243),2)",0.0,"五类归因+残差=差异金额"),
 ("流水汇总勾稽-销售未扣减",f"=SUMIFS('核验说明'!$G$306:$G$529,'核验说明'!$E$306:$E$529,\"销售未扣减\")-SUM({DET}!$M$4:$M$243)",0,"流水=明细归因列"),
 ("流水汇总勾稽-退货未上架",f"=SUMIFS('核验说明'!$G$306:$G$529,'核验说明'!$E$306:$E$529,\"退货未上架\")-SUM({DET}!$N$4:$N$243)",0,"流水=明细归因列"),
 ("流水汇总勾稽-调拨未入账",f"=SUMIFS('核验说明'!$G$306:$G$529,'核验说明'!$E$306:$E$529,\"调拨未入账\")-SUM({DET}!$O$4:$O$243)",0,"流水=明细归因列"),
 ("流水汇总勾稽-残损漏报",f"=SUMIFS('核验说明'!$G$306:$G$529,'核验说明'!$E$306:$E$529,\"残损漏报\")-SUM({DET}!$P$4:$P$243)",0,"流水=明细归因列"),
 ("流水汇总勾稽-系统同步延迟",f"=SUMIFS('核验说明'!$G$306:$G$529,'核验说明'!$E$306:$E$529,\"系统同步延迟\")-SUM({DET}!$Q$4:$Q$243)",0,"流水=明细归因列"),
 ("超卖SKU合计",f"=SUM({EV}!$J$4:$J$11)",sum(rw["oversell"] for rw in ROWS),"账面可售>0且实盘可售=0"),
]
for k,(label,formula,expected,note) in enumerate(chk,start=4):
    put(ws7,k,1,label,bold=True)
    put(ws7,k,2,(formula,expected))
    put(ws7,k,3,expected)
    put(ws7,k,4,note)
autowidth(ws7,[24,16,12,40]); wrap_all(ws7,1)

# ===== 核验说明（数据快照） =====
ws8=wb.create_sheet("核验说明")
ws8.cell(1,1,f"{ENTITY} · 核验说明与数据快照").font=TF; ws8.merge_cells("A1:I1")
ws8.cell(3,1,"本表为核验输入快照：SKU主数据、门店台账、门店×SKU盘点快照、归因业务流水。差异明细复算表通过VLOOKUP/SUMIFS引用本表。").font=NF
ws8.merge_cells("A3:I3")
for j,h in enumerate(["SKU编码","SKU名称","类别","成本单价（元/件）","月均销量（件/月）"],1): put(ws8,16,j,h,bold=True,fill=HDR)
for j2,(code,name,cat,price,base) in enumerate(SKU_DEFS):
    r=17+j2
    put(ws8,r,1,code); put(ws8,r,2,name); put(ws8,r,3,cat)
    put(ws8,r,4,price,fmt=NUM2); put(ws8,r,5,int(round(base*5))+j2,fmt=INT)
for j,h in enumerate(["门店ID","店名","省份","城市","区域","门店面积㎡","线上下单门店发货"],1): put(ws8,50,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES):
    r=51+i
    for j,v in enumerate([s[0],s[1],s[2],s[3],s[4],s[5],"是"],1):
        put(ws8,r,j,v,fmt=INT if j==6 else None)
for j,h in enumerate(["核验键","门店ID","SKU编码","账面数量（ERP期末）","实盘数量（盘点）","线上锁单数量","盘点日期","盘点人","核验期间"],1): put(ws8,62,j,h,bold=True,fill=HDR)
for idx,rw in enumerate(ROWS):
    r=63+idx
    put(ws8,r,1,f'{rw["sid"]}|{rw["code"]}'); put(ws8,r,2,rw["sid"]); put(ws8,r,3,rw["code"])
    put(ws8,r,4,rw["B"],fmt=INT); put(ws8,r,5,rw["P"],fmt=INT); put(ws8,r,6,rw["L"],fmt=INT)
    put(ws8,r,7,AUDIT_DATE,fmt="yyyy-mm-dd"); put(ws8,r,8,AUDITORS[idx//30]); put(ws8,r,9,"2026-10")
ws8.cell(304,1,"归因业务流水快照").font=TF
for j,h in enumerate(["流水号","业务日期","门店ID","SKU编码","归因类型","业务单号","差异贡献数量","单据类型","状态说明"],1): put(ws8,305,j,h,bold=True,fill=HDR)
for k,t in enumerate(TXNS):
    r=TXN0+k
    put(ws8,r,1,t["id"]); put(ws8,r,2,t["date"],fmt="yyyy-mm-dd"); put(ws8,r,3,t["store"]); put(ws8,r,4,t["sku"])
    put(ws8,r,5,t["cause"]); put(ws8,r,6,t["docno"]); put(ws8,r,7,t["qty"],fmt=INT); put(ws8,r,8,t["dtype"]); put(ws8,r,9,t["status"])
autowidth(ws8,[16,10,10,16,16,14,12,12,10]); wrap_all(ws8,1)

# ===== 校验 + 落盘 + stats =====
err=validate_formula_semantics(wb)
out=os.path.join(DEL,"门店库存差异核验报告.xlsx")
save_cached(wb,out)
print("deliverable saved:",out,"formula_semantics_max_error=",err)
stats={
 "tid":TID,"rows":len(ROWS),"stores":len(STORES),"skus":len(SKU_DEFS),"txns":len(TXNS),
 "audit_date":str(AUDIT_DATE),"period":[str(PERIOD_S),str(PERIOD_E)],
 "diff_rows":len(DIFF_ROWS),"closed_rows":len(CLOSED_ROWS),"unclosed_rows":len(UNCLOSED_ROWS),
 "grades":{k:int(v) for k,v in GRADE_CNT.items()},"impact":{k:int(v) for k,v in IMPACT_CNT.items()},
 "cause_qty":{k:int(v) for k,v in CAUSE_QTY.items()},
 "cause_amt":{k:float(v) for k,v in CAUSE_AMT.items()},
 "book":float(BOOK_TOT),"phys":float(PHYS_TOT),"diff":float(DIFF_TOT),
 "resid_qty":int(sum(rw["resid_qty"] for rw in ROWS)),"resid_amt":float(RESID_AMT),
 "oversell":int(sum(rw["oversell"] for rw in ROWS)),
 "formula_semantics_max_error":err,
 "per_store":[{
   "sid":ag["sid"],"sname":ag["sname"],"prov":ag["ss"]["prov"],"city":ag["ss"]["city"],"dist":ag["ss"]["dist"],"area":ag["ss"]["area"],
   "book_amt":float(ag["book_t"]),"phys_amt":float(ag["phys_t"]),
   "diff_amt":float(ag["ss"]["diff_amt"]),"rate":ag["ss"]["rate"],"over":ag["ss"]["over"],
   "grade":ag["ss"]["grade"],"top":ag["ss"]["top"],"top_amt":float(ag["ss"]["top_amt"]),
   "unclosed":ag["ss"]["unclosed"],"g1":ag["ss"]["g1"],"diff_n":ag["diff_n"],
   "g2":ag["g2"],"g3":ag["g3"],"unc":ag["unc"],
   "pav_rate":ag["pav_rate"],"bav_rate":ag["bav_rate"],"gap":ag["gap"],
   "phys_avail_amt":float(ag["pav_t"]),"book_avail_amt":float(ag["bav_t"]),
   "over_amt":float(ag["over_amt"]),"under_amt":float(ag["under_amt"]),
   "sug":ag["ss"]["sug"],"owner":ag["ss"]["owner"],"ddl":ag["ss"]["ddl"],
 } for ag in STORE_AGG],
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fp:
    json.dump(stats,fp,ensure_ascii=False,indent=2)
print("stats.json written")
