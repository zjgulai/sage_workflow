#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037446130405161 提交客户报价审批。大客户报价审批批次：
报价条款权限核验 + SKU行级MOQ与毛利核验 + 双币种(USD/EUR)金额折算 +
信用敞口与预付测算 + 审批结论与路径输出。品牌宇宙：棉朵BloomBaby/棉朵（上海）母婴科技有限公司。"""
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

TID = "7709037446130405161"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 12, 15)          # 报价审批批次基准日
FX = {"USD": Decimal("7.15"), "EUR": Decimal("7.82")}   # 批次固定折算率 CNY/外币单位
DISC_CAP = Decimal("0.15")             # 报价单加权折扣率授权上限
PREPAY_CAP = Decimal("0.60")           # 信用敞口所需预付比例上限
CREDIT_REVIEW_DAYS = 90                # 账期信用管理员复核线
AMOUNT_SIGNOFF = Decimal("20000000")   # 报价CNY金额总经理办会签线
MARGIN_FAIL_RATIO = Decimal("0.30")    # 行级毛利不达标金额占比驳回线
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- SKU主数据：sku, 品类, 规格, 单位, MOQ(箱), USD成本/箱, USD标准价/箱, EUR成本/箱, EUR标准价/箱, 品类毛利底线 ----------
SKUS = [
 ("DP-XL44","纸尿裤","XL码44片·24包/箱","箱",500,"620.00","890.00","575.00","825.00","0.28"),
 ("DP-L52","纸尿裤","L码52片·24包/箱","箱",500,"580.00","845.00","538.00","783.00","0.28"),
 ("DP-M60","纸尿裤","M码60片·30包/箱","箱",800,"540.00","795.00","500.00","737.00","0.28"),
 ("WP-80","湿巾","80抽·20包/箱","箱",800,"95.00","148.00","88.00","137.00","0.30"),
 ("WP-120","湿巾","120抽·12包/箱","箱",600,"135.00","212.00","125.00","196.00","0.30"),
 ("WB-60","棉柔巾","60抽·30包/箱","箱",600,"68.00","106.00","63.00","98.00","0.32"),
 ("WB-100","棉柔巾","100抽·20包/箱","箱",400,"92.00","150.00","85.00","139.00","0.32"),
 ("CR-50","护肤霜","婴儿润肤霜50ml·48瓶/箱","箱",300,"240.00","432.00","222.00","400.00","0.35"),
 ("CR-100","护肤霜","婴儿润肤霜100ml·24瓶/箱","箱",200,"390.00","722.00","361.00","669.00","0.35"),
 ("FD-100","辅食","婴儿米粉100g·48罐/箱","箱",500,"155.00","256.00","143.00","237.00","0.25"),
 ("FD-250","辅食","婴儿果泥250g·24盒/箱","箱",400,"210.00","342.00","194.00","317.00","0.25"),
 ("WS-250","洗护","婴儿洗发沐浴露250ml·24瓶/箱","箱",300,"280.00","462.00","259.00","428.00","0.30"),
]
SKU_MAP = {s[0]: dict(zip(["sku","category","spec","unit","moq","usd_cost","usd_list","eur_cost","eur_list","floor"], s)) for s in SKUS}
for s in SKU_MAP.values():
    for k in ("usd_cost","usd_list","eur_cost","eur_list","floor"): s[k] = D(s[k])

# ---------- 报价单头：qid, 客户ID, 客户名称, 币种, 报价日期, 账期天数, 预付比例, 销售员, 报价备注 ----------
QUOTES = [
 ("Q-01","C-01","星河母婴连锁集团","USD","2026-12-08",60,"0.30","陈立","星河母婴连锁年度框架续约季度单"),
 ("Q-02","C-02","蓝湾婴童超市集团","EUR","2026-12-09",90,"0.20","王倩","蓝湾婴童欧洲渠道季度补货"),
 ("Q-03","C-03","欧舒婴童零售集团","USD","2026-12-10",75,"0.35","李昂","欧舒婴童新品上市首单"),
 ("Q-04","C-04","恒康母婴商贸","EUR","2026-12-11",120,"0.15","赵敏","恒康母婴欧洲平价渠道拓展单"),
 ("Q-05","C-05","童乐多母婴商城","USD","2026-12-12",45,"0.40","孙悦","童乐多母婴商城大促备货锁价单"),
]
QUOTE_MAP = {}
for q in QUOTES:
    QUOTE_MAP[q[0]] = dict(zip(["qid","cust_id","cust_name","currency","qdate","credit_days","prepay","salesman","note"], q))
for q in QUOTE_MAP.values():
    q["qdate"] = dt(q["qdate"]); q["credit_days"] = int(q["credit_days"]); q["prepay"] = D(q["prepay"])

# ---------- 客户信用：cust_id, 客户名称, 信用等级, 信用额度CNY, 当前敞口CNY, 历史逾期次数, 信用备注 ----------
CUSTOMERS = [
 ("C-01","星河母婴连锁集团","AAA","40000000","10000000",0,"东南亚连锁母婴零售集团，年度框架客户"),
 ("C-02","蓝湾婴童超市集团","AA","20000000","15000000",1,"欧洲中端母婴超市集团，季度补货客户"),
 ("C-03","欧舒婴童零售集团","A","30000000","12000000",0,"新品引进零售客户，首单培育期"),
 ("C-04","恒康母婴商贸","B","18000000","17500000",2,"欧洲平价渠道经销商，敞口接近额度"),
 ("C-05","童乐多母婴商城","A","25000000","8000000",0,"东南亚跨境母婴电商平台，大促备货客户"),
]
CUST_MAP = {c[0]: dict(zip(["cust_id","cust_name","rating","limit","exposure","overdue","note"], c)) for c in CUSTOMERS}
for c in CUST_MAP.values():
    c["limit"] = D(c["limit"]); c["exposure"] = D(c["exposure"]); c["overdue"] = int(c["overdue"])

# ---------- SKU报价明细：lid, 报价单号, SKU, 数量(箱), 报价单价(外币/箱), 行备注 ----------
LINES = [
 ("L-001","Q-01","DP-XL44",1000,"870.00","常规订单"),
 ("L-002","Q-01","DP-L52",800,"830.00","常规订单"),
 ("L-003","Q-01","DP-M60",1200,"770.00","常规订单"),
 ("L-004","Q-01","WP-80",1500,"142.00","常规订单"),
 ("L-005","Q-01","WP-120",900,"200.00","常规订单"),
 ("L-006","Q-01","WB-60",1000,"102.00","常规订单"),
 ("L-007","Q-01","WB-100",700,"144.00","常规订单"),
 ("L-008","Q-01","CR-50",400,"400.00","常规订单"),
 ("L-009","Q-01","FD-100",600,"245.00","常规订单"),
 ("L-010","Q-01","WS-250",500,"430.00","常规订单"),
 ("L-011","Q-02","CR-100",300,"575.00","欧洲仓直发"),
 ("L-012","Q-02","CR-50",500,"365.00","常规订单"),
 ("L-013","Q-02","FD-250",800,"270.00","常规订单"),
 ("L-014","Q-02","FD-100",600,"198.00","常规订单"),
 ("L-015","Q-02","WS-250",400,"395.00","常规订单"),
 ("L-016","Q-02","WP-120",1200,"180.00","欧洲仓直发"),
 ("L-017","Q-02","WP-80",1500,"128.00","常规订单"),
 ("L-018","Q-02","WB-100",800,"128.00","常规订单"),
 ("L-019","Q-02","WB-60",1000,"93.00","常规订单"),
 ("L-020","Q-03","DP-XL44",1100,"865.00","常规订单"),
 ("L-021","Q-03","DP-L52",900,"815.00","常规订单"),
 ("L-022","Q-03","WP-80",700,"138.00","客户意向备货量，待确认加量"),
 ("L-023","Q-03","WP-120",700,"195.00","常规订单"),
 ("L-024","Q-03","WB-60",500,"101.00","门店试销备货"),
 ("L-025","Q-03","WB-100",600,"140.00","常规订单"),
 ("L-026","Q-03","CR-50",350,"360.00","引流款试探价"),
 ("L-027","Q-03","FD-100",700,"240.00","常规订单"),
 ("L-028","Q-03","WS-250",350,"420.00","常规订单"),
 ("L-029","Q-04","DP-XL44",900,"810.00","常规订单"),
 ("L-030","Q-04","DP-L52",800,"770.00","常规订单"),
 ("L-031","Q-04","WP-80",1200,"132.00","常规订单"),
 ("L-032","Q-04","WP-120",900,"188.00","常规订单"),
 ("L-033","Q-04","WB-60",700,"95.00","常规订单"),
 ("L-034","Q-04","WB-100",600,"134.00","常规订单"),
 ("L-035","Q-04","CR-50",300,"395.00","常规订单"),
 ("L-036","Q-04","FD-100",800,"228.00","常规订单"),
 ("L-037","Q-05","FD-100",1000,"210.00","大促首批交付"),
 ("L-038","Q-05","FD-250",900,"285.00","常规订单"),
 ("L-039","Q-05","FD-100",800,"208.00","大促补货批"),
 ("L-040","Q-05","CR-100",400,"605.00","常规订单"),
 ("L-041","Q-05","CR-50",500,"375.00","常规订单"),
 ("L-042","Q-05","FD-250",600,"290.00","常规订单"),
 ("L-043","Q-05","WS-250",300,"410.00","常规订单"),
 ("L-044","Q-05","WB-100",700,"140.00","常规订单"),
]
assert len(LINES) == 44 and len(SKUS) == 12 and len(QUOTES) == 5 and len(CUSTOMERS) == 5

# ---------- 行级计算 ----------
LINE_CALC = []
for lid, qid, sku, qty, price, note in LINES:
    s = SKU_MAP[sku]; q = QUOTE_MAP[qid]; cur = q["currency"]
    cost = s["usd_cost"] if cur == "USD" else s["eur_cost"]
    listp = s["usd_list"] if cur == "USD" else s["eur_list"]
    price = D(price)
    amount = money(D(qty) * price)
    list_amount = money(D(qty) * listp)
    disc = D(1) - price / listp
    margin = (price - cost) / price
    moq_ok = qty >= s["moq"]
    margin_ok = margin >= s["floor"]
    passed = moq_ok and margin_ok
    fail_type = "—" if passed else ("MOQ与毛利双不达标" if (not moq_ok and not margin_ok) else ("MOQ不足" if not moq_ok else "毛利不足"))
    LINE_CALC.append(dict(lid=lid, qid=qid, sku=sku, qty=qty, price=price, note=note,
                          category=s["category"], moq=s["moq"], cost=cost, listp=listp, floor=s["floor"],
                          amount=amount, list_amount=list_amount, disc=disc, margin=margin,
                          moq_ok=moq_ok, margin_ok=margin_ok, passed=passed, fail_type=fail_type,
                          currency=cur))
assert sum(1 for l in LINE_CALC if not l["passed"]) == 3
assert [l["lid"] for l in LINE_CALC if not l["passed"]] == ["L-022","L-024","L-026"]
assert [l["fail_type"] for l in LINE_CALC if not l["passed"]] == ["MOQ不足","MOQ不足","毛利不足"]

# ---------- 报价单级计算 ----------
QUOTE_CALC = {}
for qid, q in QUOTE_MAP.items():
    lines = [l for l in LINE_CALC if l["qid"] == qid]
    assert lines, qid
    foreign = money(sum((l["amount"] for l in lines), Decimal("0.00")))
    list_total = money(sum((l["list_amount"] for l in lines), Decimal("0.00")))
    fx = FX[q["currency"]]
    cny = money(foreign * fx)
    disc_rate = D(1) - foreign / list_total
    cust = CUST_MAP[q["cust_id"]]
    # G1 条款权限：加权折扣率≤15%
    g1 = disc_rate <= DISC_CAP
    # G2 行级：全行通过→通过；毛利不达标金额占比>30%→不通过；否则需修订
    fail_lines = [l for l in lines if not l["passed"]]
    margin_fail_amt = money(sum((l["amount"] for l in lines if not l["margin_ok"]), Decimal("0.00")))
    fail_amt = money(sum((l["amount"] for l in fail_lines), Decimal("0.00")))
    margin_fail_ratio = margin_fail_amt / foreign if foreign else Decimal("0")
    fail_ratio = fail_amt / foreign if foreign else Decimal("0")
    if not fail_lines:
        g2 = "通过"
    elif margin_fail_ratio > MARGIN_FAIL_RATIO:
        g2 = "不通过"
    else:
        g2 = "需修订"
    # G3 信用敞口：当前敞口+本单信用敞口增量≤额度→通过；超限但所需预付≤60%→有条件通过；否则不通过
    exposure = money(cust["exposure"])
    increment = money(cny * (D(1) - q["prepay"]))
    exposure_total = money(exposure + increment)
    headroom = cust["limit"] - exposure
    required_prepay = max(q["prepay"], (cny - headroom) / cny)
    if exposure_total <= cust["limit"]:
        g3 = "通过"
    elif required_prepay <= PREPAY_CAP:
        g3 = "有条件通过"
    else:
        g3 = "不通过"
    # G4 折算勾稽：分币种折算差=0（本批数据自洽，恒通过）
    g4 = True
    # 最终结论
    if (not g1) or g2 == "不通过" or g3 == "不通过":
        conclusion = "驳回"
    elif g2 == "需修订" or g3 == "有条件通过":
        conclusion = "有条件通过"
    else:
        conclusion = "通过"
    # 审批路径
    if conclusion == "驳回":
        path = "销售经理退回·销售代表修改重报"
    else:
        tier = "销售总监+财务总监复核" if disc_rate > D("0.10") else ("销售总监终审" if disc_rate > D("0.05") else "销售经理终审")
        path = ("销售经理初审→条件确认→" if conclusion == "有条件通过" else "") + tier
        if cny > AMOUNT_SIGNOFF:
            path += "→总经理办会签"
        if q["credit_days"] > CREDIT_REVIEW_DAYS:
            path += "→信用管理员复核"
    # SLA与截止日
    if conclusion == "驳回":
        sla = 3
    elif conclusion == "有条件通过":
        sla = 8
    else:
        sla = 7 if disc_rate > D("0.10") else (5 if disc_rate > D("0.05") else 4)
    if conclusion != "驳回" and cny > AMOUNT_SIGNOFF:
        sla += 2
    due = BASE_DATE + timedelta(days=sla)
    priority = 1 if conclusion == "驳回" else (2 if conclusion == "有条件通过" else 3)
    # 条件项文本
    if conclusion == "通过":
        cond = "无"
    else:
        cond = ("折扣率超15%授权上限" if not g1 else
                "行级毛利不达标金额占比超30%" if g2 == "不通过" else
                "信用敞口所需预付超60%上限" if g3 == "不通过" else
                "不达标行需剔除/提价/客户加量后重报" if g2 == "需修订" else
                "预付比例须提高至所需预付比例以上")
        if q["credit_days"] > CREDIT_REVIEW_DAYS:
            cond += "；账期超90天需信用管理员复核"
    QUOTE_CALC[qid] = dict(q=q, lines=lines, foreign=foreign, list_total=list_total, fx=fx, cny=cny,
                           disc_rate=disc_rate, cust=cust, g1=g1, g2=g2, g3=g3, g4=g4,
                           fail_lines=fail_lines, fail_count=len(fail_lines), fail_amt=fail_amt,
                           fail_ratio=fail_ratio, margin_fail_amt=margin_fail_amt, margin_fail_ratio=margin_fail_ratio,
                           exposure=exposure, increment=increment, exposure_total=exposure_total,
                           headroom=headroom, required_prepay=required_prepay,
                           conclusion=conclusion, path=path, sla=sla, due=due, priority=priority, cond=cond,
                           tier=("超授权上限" if disc_rate > D("0.15") else ("销售总监+财务总监复核" if disc_rate > D("0.10") else ("销售总监终审" if disc_rate > D("0.05") else "销售经理终审"))))

QORDER = [q[0] for q in QUOTES]
QCALC = [QUOTE_CALC[qid] for qid in QORDER]
CNT = Counter(c["conclusion"] for c in QCALC)
assert {s: CNT[s] for s in ("通过","有条件通过","驳回")} == {"通过":1,"有条件通过":2,"驳回":2}
assert {c["q"]["qid"]: c["conclusion"] for c in QCALC} == {"Q-01":"通过","Q-02":"有条件通过","Q-03":"有条件通过","Q-04":"驳回","Q-05":"驳回"}
assert QUOTE_CALC["Q-01"]["path"] == "销售经理终审→总经理办会签"
assert QUOTE_CALC["Q-02"]["path"] == "销售经理初审→条件确认→销售总监+财务总监复核"
assert QUOTE_CALC["Q-03"]["path"] == "销售经理初审→条件确认→销售总监终审"
assert QUOTE_CALC["Q-04"]["path"] == "销售经理退回·销售代表修改重报"
assert QUOTE_CALC["Q-05"]["path"] == "销售经理退回·销售代表修改重报"
assert [c["sla"] for c in QCALC] == [6,8,8,3,3]

# 汇总闭合
FOREIGN = {cur: money(sum((l["amount"] for l in LINE_CALC if l["currency"]==cur), Decimal("0.00"))) for cur in ("USD","EUR")}
CNY_BY_CUR = {cur: money(FOREIGN[cur]*FX[cur]) for cur in ("USD","EUR")}
BATCH_CNY = money(sum((c["cny"] for c in QCALC), Decimal("0.00")))
assert (FOREIGN["USD"],FOREIGN["EUR"],CNY_BY_CUR["USD"],CNY_BY_CUR["EUR"],BATCH_CNY) == \
       (Decimal("7526800.00"),Decimal("3571600.00"),Decimal("53816620.00"),Decimal("27929912.00"),Decimal("81746532.00"))
assert CNY_BY_CUR["USD"] + CNY_BY_CUR["EUR"] == BATCH_CNY
assert sum(c["foreign"] for c in QCALC if c["q"]["currency"]=="USD") == FOREIGN["USD"]
assert sum(c["foreign"] for c in QCALC if c["q"]["currency"]=="EUR") == FOREIGN["EUR"]
assert sum(c["cny"] for c in QCALC) == BATCH_CNY
PASS_LINES = sum(1 for l in LINE_CALC if l["passed"])
FAIL_LINES = len(LINE_CALC) - PASS_LINES
MOQ_FAIL = sum(1 for l in LINE_CALC if not l["moq_ok"])
MARGIN_FAIL = sum(1 for l in LINE_CALC if not l["margin_ok"])
BOTH_FAIL = sum(1 for l in LINE_CALC if (not l["moq_ok"]) and (not l["margin_ok"]))
assert (PASS_LINES,FAIL_LINES,MOQ_FAIL,MARGIN_FAIL,BOTH_FAIL) == (41,3,2,1,0)
assert FAIL_LINES == MOQ_FAIL + MARGIN_FAIL - BOTH_FAIL
CREDIT_FAIL = sum(1 for c in QCALC if c["g3"]=="不通过")
CREDIT_COND = sum(1 for c in QCALC if c["g3"]=="有条件通过")
DISC_FAIL = sum(1 for c in QCALC if not c["g1"])
ROW_REVISION = sum(1 for c in QCALC if c["g2"]=="需修订")
assert (CREDIT_FAIL,CREDIT_COND,DISC_FAIL,ROW_REVISION) == (1,1,1,1)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, RATE4 = '0.00', '0.000000%', '#,##0', '0.0000'
PCT2 = '0.00%'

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

# ---------- meta：从 wave65 brief 组二段逐字提取 ----------
def load_group2_meta():
    brief = open(os.path.join(ROOT,"tmp","wave65_brief.md"),encoding="utf-8").read()
    sec = brief.split("### 组二")[1].split("### 组三")[0]
    blocks = [b.strip() for b in re.findall(r"```\s*\n(.*?)```", sec, re.S)]
    assert len(blocks) >= 3, blocks
    skill_desc, roles, ability_options = blocks[0], blocks[1], blocks[2]
    assert skill_desc.startswith("关键客户销售工作流") and "销售与渠道管理" in skill_desc
    assert roles == "销售经理、销售总监、报价专员、大客户销售代表、财务法务专员、信用管理员"
    assert ability_options == "报价条款权限核验 ||| SKU行级MOQ与毛利核验 ||| 双币种金额折算 ||| 信用敞口与预付测算 ||| 审批结论与路径输出"
    return skill_desc, roles, ability_options
SKILL_DESC, ROLES, ABILITY_OPTIONS = load_group2_meta()
ABILITY_PICK = [0,1,2,3,4]

# 折扣率均值/标准差按 M 列口径（ROUND(...,6) 后的单元格值）计算，与 AVERAGE/STDEV.S 公式一致
DISC_CELLS=[xl_round(1-float(c["foreign"])/float(c["list_total"]),6) for c in QCALC]
DISC_MEAN_F=sum(DISC_CELLS)/len(DISC_CELLS)
DISC_STDEV_F=(sum((x-DISC_MEAN_F)**2 for x in DISC_CELLS)/(len(DISC_CELLS)-1))**0.5

def cell_required_prepay(c):
    Kf=xl_round(float(c["foreign"])*float(FX[c["q"]["currency"]]),2)
    Qf=float(c["cust"]["limit"])-float(c["cust"]["exposure"])
    return max(float(c["q"]["prepay"]),xl_round((Kf-Qf)/Kf,6))
REQUIRED_PREPAY_CELLS=[cell_required_prepay(c) for c in QCALC]

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"报价任务书",f"{ENTITY} · 大客户报价审批批次任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["批次","2026年12月大客户报价审批批次"],["审批基准日","2026-12-15"],
 ["报价单","5份大客户报价单，合计44行SKU报价明细"],["币种","USD、EUR双币种，按批次固定汇率折算CNY"],
 ["输出","大客户报价审批核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"权限与条款规则",f"{ENTITY} · 报价条款权限规则",["规则","口径","优先级"],[
 ["折扣率口径","报价单折扣率=1-Σ报价金额/Σ标准价金额，按报价币种计算","1"],
 ["折扣档位","≤5%销售经理审批；5%~10%销售总监终审；10%~15%销售总监+财务总监复核；>15%超授权上限","2"],
 ["账期复核","账期>90天加挂信用管理员复核，不改变结论","3"],
 ["金额会签","报价金额折CNY>2000万元加挂总经理办会签","4"],
 ["预付比例","报价单头约定预付比例，用于信用敞口测算","5"],
 ["SLA","驳回3天/有条件通过8天/通过按折扣档4~7天，金额会签另加2天","执行"]],[18,96,12])
sheet_table(wb,"汇率与底线",f"{ENTITY} · 折算率与毛利底线",["项目","数值","单位","说明"],[
 ["USD","7.15","CNY/USD","批次固定折算率（卖出价）"],["EUR","7.82","CNY/EUR","批次固定折算率（卖出价）"],
 ["纸尿裤毛利底线","0.28","—","行毛利率=(单价-成本)/单价"],["湿巾毛利底线","0.30","—","同上"],
 ["棉柔巾毛利底线","0.32","—","同上"],["护肤霜毛利底线","0.35","—","同上"],
 ["辅食毛利底线","0.25","—","同上"],["洗护毛利底线","0.30","—","同上"],
 ["MOQ口径","订购数量≥SKU MOQ即达标，不足为行级缺口","—","行级判定"]],[22,14,12,72])
sheet_table(wb,"信用与审批路径",f"{ENTITY} · 信用敞口与审批路径规则",["规则","口径","优先级"],[
 ["信用敞口增量","报价金额CNY×(1-预付比例)","1"],
 ["敞口合计","客户当前敞口+本单信用敞口增量","2"],
 ["额度判定","敞口合计≤信用额度为通过；超限时计算所需预付比例","3"],
 ["所需预付","max(现预付,1-(额度-当前敞口)/报价CNY)；>60%判定信用不可行","4"],
 ["结论判定","任一门禁不通过→驳回；存在需修订/需预付→有条件通过；全通过→通过","5"],
 ["审批路径","驳回退回修改；条件确认后按折扣档定终审；金额/账期触发加挂环节","执行"]],[22,72,14])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["报价单计数","5份报价单互斥分类","通过+有条件通过+驳回=5"],
 ["行级计数","44行SKU明细逐行判定","通过行+不通过行=44"],
 ["币种折算","USD/EUR分币种折CNY，不混算","分币种CNY合计=批次CNY总额"],
 ["金额勾稽","外币金额×汇率=CNY金额","各币种折算差=0"],
 ["百分比","数量占比与比率","0.000000%六位小数"],["金额","Decimal+ROUND_HALF_UP","保留2位"]],[22,66,56])
wb.save(os.path.join(ATT,"附件01_报价审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"报价单主数据",f"{ENTITY} · 5份大客户报价单主数据",["报价单号","客户ID","客户名称","币种","报价日期","账期天数","预付比例","销售员","报价备注"],
 [[q["qid"],q["cust_id"],q["cust_name"],q["currency"],q["qdate"],q["credit_days"],float(q["prepay"]),q["salesman"],q["note"]] for q in QUOTE_MAP.values()],
 [10,10,20,8,12,10,10,10,44],{5:"yyyy-mm-dd",7:PCT2})
sheet_table(wb,"字段口径",f"{ENTITY} · 报价单字段口径",["字段","说明"],[
 ["报价单号","Q-01至Q-05，本批次5份大客户报价单唯一标识"],["币种","USD或EUR，单内行项币种与报价单一致"],
 ["账期天数","客户约定付款账期，超过90天触发信用管理员复核"],["预付比例","报价金额中预付部分占比，用于信用敞口测算"],
 ["销售员","大客户销售代表，报价提交人"],["报价备注","业务背景说明，不改变核验口径"]],[16,100])
wb.save(os.path.join(ATT,"附件02_客户报价单主数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU报价明细",f"{ENTITY} · 44行SKU报价明细台账",["行ID","报价单号","SKU","数量(箱)","报价单价(外币/箱)","行备注"],
 [[l["lid"],l["qid"],l["sku"],l["qty"],float(l["price"]),l["note"]] for l in LINE_CALC],
 [10,10,12,10,18,40],{4:INT,5:NUM2},
 [f"数量单位为箱；单价币种与所属报价单币种一致（USD/EUR）；SKU主数据与毛利底线见附件04。"])
sheet_table(wb,"明细口径",f"{ENTITY} · 明细口径说明",["项目","口径"],[
 ["行ID","L-001至L-044，全批次唯一标识"],["报价单号","明细归属报价单，行项币种=报价单币种"],
 ["数量","客户订购数量，单位箱；MOQ达标判定以附件04为准"],["报价单价","客户协商单价，外币/箱；折扣率与毛利率由该价与SKU主数据复算"],
 ["行备注","业务备注，不构成核验结论"]],[16,100])
wb.save(os.path.join(ATT,"附件03_SKU报价明细台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU主数据",f"{ENTITY} · 12个SKU主数据与价格",["SKU","品类","规格","单位","MOQ(箱)","USD成本价/箱","USD标准价/箱","EUR成本价/箱","EUR标准价/箱","毛利底线"],
 [[s["sku"],s["category"],s["spec"],s["unit"],s["moq"],float(s["usd_cost"]),float(s["usd_list"]),float(s["eur_cost"]),float(s["eur_list"]),float(s["floor"])] for s in SKU_MAP.values()],
 [12,10,30,8,10,14,14,14,14,10],{5:INT,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:PCT2})
sheet_table(wb,"品类毛利底线",f"{ENTITY} · 品类毛利底线",["品类","毛利底线","判定口径"],[
 ["纸尿裤","0.28","行毛利率≥底线为达标"],["湿巾","0.30","同上"],["棉柔巾","0.32","同上"],
 ["护肤霜","0.35","同上"],["辅食","0.25","同上"],["洗护","0.30","同上"]],[16,12,80],{2:PCT2})
wb.save(os.path.join(ATT,"附件04_SKU主数据与毛利底线.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"客户信用台账",f"{ENTITY} · 5家客户信用台账",["客户ID","客户名称","信用等级","信用额度(CNY)","当前敞口(CNY)","历史逾期次数","信用备注"],
 [[c["cust_id"],c["cust_name"],c["rating"],float(c["limit"]),float(c["exposure"]),c["overdue"],c["note"]] for c in CUST_MAP.values()],
 [10,20,10,16,16,12,60],{4:'#,##0',5:'#,##0',6:INT})
sheet_table(wb,"信用口径",f"{ENTITY} · 信用敞口口径",["项目","口径"],[
 ["信用额度","客户授信上限，单位CNY元"],["当前敞口","已发货未回款+在途订单占用额度，单位CNY元"],
 ["敞口增量","本报价单信用敞口部分=报价金额CNY×(1-预付比例)"],["敞口合计","当前敞口+本单敞口增量，须≤信用额度"],
 ["所需预付","敞口合计超限时，使敞口合计=额度所需的最低预付比例"],["逾期记录","历史逾期次数供信用管理员复核参考，不直接改判"]],[16,100])
wb.save(os.path.join(ATT,"附件05_客户信用台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
QH="'核验说明'!$A$17:$I$21"; SK="'核验说明'!$A$25:$J$36"; CU="'核验说明'!$A$40:$G$44"; RA="'核验说明'!$A$48:$B$49"
ZJ="'报价单逐项核验'"; XJ="'SKU行级核验'"

# Sheet1 审批结论总览
ws=wb.create_sheet("审批结论总览")
ws.cell(1,1,f"{ENTITY} · 大客户报价审批核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"审批基准日",BASE_DATE,"yyyy-mm-dd"),(4,"USD→CNY汇率",float(FX["USD"]),RATE4),(5,"EUR→CNY汇率",float(FX["EUR"]),RATE4),
 (6,"折扣权限上限",float(DISC_CAP),PCT6),(7,"信用预付上限",float(PREPAY_CAP),PCT6),(8,"账期信用复核线",CREDIT_REVIEW_DAYS,INT),
 (9,"金额会签线(CNY)",float(AMOUNT_SIGNOFF),NUM2),(10,"行级毛利驳回占比线",float(MARGIN_FAIL_RATIO),PCT6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["报价单数",(f"=COUNTA({ZJ}!A4:A8)",5),"本批次大客户报价审批"],
 ["SKU报价行数",(f"=COUNTA({XJ}!A4:A47)",44),"5份报价单合计明细行"],
 ["USD报价外币合计",(f"=SUMIF({ZJ}!D4:D8,\"USD\",{ZJ}!I4:I8)",float(FOREIGN['USD'])),"分币种汇总，不混算"],
 ["EUR报价外币合计",(f"=SUMIF({ZJ}!D4:D8,\"EUR\",{ZJ}!I4:I8)",float(FOREIGN['EUR'])),"分币种汇总，不混算"],
 ["批次报价金额CNY",(f"=SUM({ZJ}!K4:K8)",float(BATCH_CNY)),"外币×固定汇率折算"],
 ["通过",(f"=COUNTIF({ZJ}!AF4:AF8,\"通过\")",1),"三门禁全通过"],
 ["有条件通过",(f"=COUNTIF({ZJ}!AF4:AF8,\"有条件通过\")",2),"需修订或需预付"],
 ["驳回",(f"=COUNTIF({ZJ}!AF4:AF8,\"驳回\")",2),"权限/行级/信用任一不通过"],
 ["行级不通过行数",(f"=COUNTIF({XJ}!V4:V47,\"不通过\")",FAIL_LINES),"MOQ或毛利不达标"],
 ["信用敞口超限",(f"=COUNTIF({ZJ}!Y4:Y8,\"不通过\")",CREDIT_FAIL),"所需预付>60%上限"],
 ["折扣超授权",(f"=COUNTIF({ZJ}!W4:W8,\"不通过\")",DISC_FAIL),"加权折扣率>15%"],
]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if j==2 and i in (16,17,18) else INT if j==2 else None)
autowidth(ws,[24,34,56]); wrap_all(ws,1)

# Sheet2 币种折算复算
ws=sheet_table(wb,"币种折算复算",f"{ENTITY} · 双币种金额折算复算",["报价单号","币种","外币金额","汇率","CNY金额","折算差异","折算校验"],
 [[qid,(f"={ZJ}!D{4+i}",QCALC[i]["q"]["currency"]),(f"={ZJ}!I{4+i}",float(QCALC[i]["foreign"])),(f"={ZJ}!J{4+i}",float(FX[QCALC[i]["q"]["currency"]])),(f"={ZJ}!K{4+i}",float(QCALC[i]["cny"])),(f"=ROUND(C{4+i}*D{4+i}-E{4+i},2)",0.0),(f"=IF(ABS(C{4+i}*D{4+i}-E{4+i})<0.005,\"通过\",\"不通过\")","通过")] for i,qid in enumerate(QORDER)],
 [10,8,16,10,18,12,12],{3:NUM2,4:RATE4,5:NUM2,6:NUM2})
put(ws,11,1,"分币种汇总",bold=True); ws.merge_cells("A11:F11")
for j,h in enumerate(["币种","外币合计","折CNY合计","汇率","折算差异","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
ws.cell(13,1,"USD"); put(ws,13,2,(f"=SUMIF({ZJ}!D4:D8,\"USD\",{ZJ}!I4:I8)",float(FOREIGN['USD'])),fmt=NUM2)
put(ws,13,3,(f"=SUMIF({ZJ}!D4:D8,\"USD\",{ZJ}!K4:K8)",float(CNY_BY_CUR['USD'])),fmt=NUM2)
put(ws,13,4,(f"=VLOOKUP(A13,{RA},2,FALSE)",float(FX['USD'])),fmt=RATE4)
put(ws,13,5,(f"=ROUND(B13*D13-C13,2)",0.0),fmt=NUM2); put(ws,13,6,"USD报价单外币合计×汇率=CNY合计")
ws.cell(14,1,"EUR"); put(ws,14,2,(f"=SUMIF({ZJ}!D4:D8,\"EUR\",{ZJ}!I4:I8)",float(FOREIGN['EUR'])),fmt=NUM2)
put(ws,14,3,(f"=SUMIF({ZJ}!D4:D8,\"EUR\",{ZJ}!K4:K8)",float(CNY_BY_CUR['EUR'])),fmt=NUM2)
put(ws,14,4,(f"=VLOOKUP(A14,{RA},2,FALSE)",float(FX['EUR'])),fmt=RATE4)
put(ws,14,5,(f"=ROUND(B14*D14-C14,2)",0.0),fmt=NUM2); put(ws,14,6,"EUR报价单外币合计×汇率=CNY合计")
put(ws,16,1,"批次CNY总额",bold=True); put(ws,16,2,(f"=SUM({ZJ}!K4:K8)",float(BATCH_CNY)),fmt=NUM2,bold=True)
put(ws,16,3,("=C13+C14",float(BATCH_CNY)),fmt=NUM2); put(ws,16,4,(f"=ROUND(C16-B16,2)",0.0),fmt=NUM2); put(ws,16,5,(f"=IF(ABS(D16)<0.005,\"通过\",\"失败\")","通过"))
put(ws,18,1,"折算口径",bold=True); ws.merge_cells("A18:F18")
for k,n in enumerate(["USD/EUR分币种分别折算，不先混合外币金额再折算；汇率为批次固定卖出价，逐行与汇总两级勾稽差均为0。"],19):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[10,8,16,10,18,12,12]); wrap_all(ws,1)

# Sheet3 SKU行级核验（44行）
line_headers=["行ID","报价单号","SKU","品类","数量(箱)","报价单价(外币/箱)","MOQ(箱)","USD成本价","USD标准价","EUR成本价","EUR标准价","毛利底线","币种","成本价","标准价","报价金额(外币)","标准价金额(外币)","行折扣率","行毛利率","MOQ判定","毛利判定","行判定","失败类型","不达标金额","毛利不达标金额","MOQ不达标金额","行备注"]
line_rows=[]
for idx,l in enumerate(LINE_CALC):
    r=idx+4
    cost_f = l["cost"]; list_f = l["listp"]
    row=[l["lid"],l["qid"],l["sku"],
      (f"=VLOOKUP(C{r},{SK},2,FALSE)",l["category"]),
      l["qty"],
      float(l["price"]),
      (f"=VLOOKUP(C{r},{SK},5,FALSE)",float(l["moq"])),
      (f"=VLOOKUP(C{r},{SK},6,FALSE)",float(SKU_MAP[l["sku"]]["usd_cost"])),
      (f"=VLOOKUP(C{r},{SK},7,FALSE)",float(SKU_MAP[l["sku"]]["usd_list"])),
      (f"=VLOOKUP(C{r},{SK},8,FALSE)",float(SKU_MAP[l["sku"]]["eur_cost"])),
      (f"=VLOOKUP(C{r},{SK},9,FALSE)",float(SKU_MAP[l["sku"]]["eur_list"])),
      (f"=VLOOKUP(C{r},{SK},10,FALSE)",float(l["floor"])),
      (f"=VLOOKUP(B{r},{QH},4,FALSE)",l["currency"]),
      (f'=IF(M{r}="USD",H{r},J{r})',float(cost_f)),
      (f'=IF(M{r}="USD",I{r},K{r})',float(list_f)),
      (f"=E{r}*F{r}",float(l["amount"])),
      (f"=E{r}*O{r}",float(l["list_amount"])),
      (f"=ROUND(1-F{r}/O{r},6)",xl_round(1-float(l["price"])/float(list_f),6)),
      (f"=ROUND((F{r}-N{r})/F{r},6)",xl_round((float(l["price"])-float(cost_f))/float(l["price"]),6)),
      (f'=IF(E{r}>=G{r},"达标","不足")',"达标" if l["moq_ok"] else "不足"),
      (f'=IF(S{r}>=L{r},"达标","不足")',"达标" if l["margin_ok"] else "不足"),
      (f'=IF(AND(T{r}="达标",U{r}="达标"),"通过","不通过")',"通过" if l["passed"] else "不通过"),
      (f'=IF(V{r}="通过","—",IF(AND(T{r}="不足",U{r}="不足"),"MOQ与毛利双不达标",IF(T{r}="不足","MOQ不足","毛利不足")))',l["fail_type"]),
      (f'=IF(V{r}="不通过",P{r},0)',float(l["amount"]) if not l["passed"] else 0.0),
      (f'=IF(U{r}="不足",P{r},0)',float(l["amount"]) if not l["margin_ok"] else 0.0),
      (f'=IF(T{r}="不足",P{r},0)',float(l["amount"]) if not l["moq_ok"] else 0.0),
      l["note"]]
    line_rows.append(row)
ws=sheet_table(wb,"SKU行级核验",f"{ENTITY} · 44行SKU行级MOQ与毛利核验",line_headers,line_rows,
 [10,10,12,10,10,14,10,12,12,12,12,10,8,12,12,14,16,10,10,10,10,10,14,14,14,14,24],
 {5:NUM2,6:INT,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:PCT6,16:NUM2,17:NUM2,18:PCT6,19:PCT6,24:NUM2,25:NUM2,26:NUM2},
 ["行判定=MOQ达标且毛利率≥品类底线；成本价/标准价按行所属报价单币种取USD或EUR列；金额单位为报价币种。"])
# 行级分报价单汇总（行50起）
put(ws,50,1,"按报价单汇总",bold=True); ws.merge_cells("A50:Z50")
roll_headers=["报价单号","行数","不通过行数","不通过金额(外币)","报价金额(外币)","不通过占比","毛利不达标金额(外币)","毛利不达标占比","行级结论"]
for j,h in enumerate(roll_headers,1): put(ws,51,j,h,bold=True,fill=HDR)
for i,qid in enumerate(QORDER):
    r=52+i; c=QUOTE_CALC[qid]
    vals=[qid,
      (f'=COUNTIF($B$4:$B$47,A{r})',float(c["fail_count"]+sum(1 for l in c["lines"] if l["passed"]))),
      (f'=COUNTIFS($B$4:$B$47,A{r},$V$4:$V$47,"不通过")',float(c["fail_count"])),
      (f'=SUMIFS($X$4:$X$47,$B$4:$B$47,A{r})',float(c["fail_amt"])),
      (f'=SUMIFS($P$4:$P$47,$B$4:$B$47,A{r})',float(c["foreign"])),
      (f'=ROUND(D{r}/E{r},6)',xl_round(float(c["fail_amt"])/float(c["foreign"]),6)),
      (f'=SUMIFS($Y$4:$Y$47,$B$4:$B$47,A{r})',float(c["margin_fail_amt"])),
      (f'=ROUND(G{r}/E{r},6)',xl_round(float(c["margin_fail_amt"])/float(c["foreign"]),6)),
      (f'=IF(C{r}=0,"通过",IF(H{r}>0.30,"不通过","需修订"))',c["g2"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j in (6,8) else NUM2 if j in (4,5,7) else INT if j==2 else None)
# fix COUNTIF expected: recompute line count per quote
for i,qid in enumerate(QORDER):
    r=52+i; n=sum(1 for l in LINE_CALC if l["qid"]==qid)
    ws.cell(r,2).value=f'=COUNTIF($B$4:$B$47,A{r})'
# NOTE: EXPECT for B col rollup was set with wrong value; rebuild EXPECT entries manually below
for i,qid in enumerate(QORDER):
    r=52+i; n=sum(1 for l in LINE_CALC if l["qid"]==qid)
    EXPECT[("SKU行级核验",f"B{r}")]=float(n)

# Sheet4 报价单逐项核验（5行）
q_headers=["报价单号","客户ID","客户名称","币种","报价日期","账期天数","预付比例","销售员","外币金额合计","汇率","报价金额CNY","标准价金额合计","折扣率","折扣档位","信用额度CNY","当前敞口CNY","信用余量","信用敞口增量","敞口合计","敞口缺口","所需预付比例","账期复核","G1条款权限","G2行级核验","G3信用敞口","G4折算核验","行级不通过数","行级不通过金额","行级不通过占比","毛利不达标金额","毛利不达标占比","最终结论","条件项","审批路径","SLA天数","处理截止日","优先级"]
q_rows=[]
for i,qid in enumerate(QORDER):
    r=i+4; c=QUOTE_CALC[qid]; q=c["q"]; cust=c["cust"]
    I_f=float(c["foreign"]); J_f=float(FX[q["currency"]]); K_f=float(xl_round(I_f*J_f,2))
    L_f=float(c["list_total"]); M_f=xl_round(1-I_f/L_f,6)
    O_f=float(cust["limit"]); P_f=float(cust["exposure"]); Q_f=O_f-P_f
    R_f=xl_round(K_f*(1-float(q["prepay"])),2); S_f=P_f+R_f; T_f=max(S_f-O_f,0.0)
    U_f=max(float(q["prepay"]),xl_round((K_f-Q_f)/K_f,6))
    AA_f=float(c["fail_count"]); AB_f=float(c["fail_amt"]); AC_f=xl_round(AB_f/I_f,6)
    AD_f=float(c["margin_fail_amt"]); AE_f=xl_round(AD_f/I_f,6)
    path_exp=c["path"]; cond_exp=c["cond"]
    row=[qid,
      (f"=VLOOKUP(A{r},{QH},2,FALSE)",q["cust_id"]),
      (f"=VLOOKUP(A{r},{QH},3,FALSE)",q["cust_name"]),
      (f"=VLOOKUP(A{r},{QH},4,FALSE)",q["currency"]),
      (f"=VLOOKUP(A{r},{QH},5,FALSE)",to_excel(q["qdate"])),
      (f"=VLOOKUP(A{r},{QH},6,FALSE)",float(q["credit_days"])),
      (f"=VLOOKUP(A{r},{QH},7,FALSE)",float(q["prepay"])),
      (f"=VLOOKUP(A{r},{QH},8,FALSE)",q["salesman"]),
      (f"=SUMIFS({XJ}!$P$4:$P$47,{XJ}!$B$4:$B$47,A{r})",I_f),
      (f"=VLOOKUP(D{r},{RA},2,FALSE)",J_f),
      (f"=ROUND(I{r}*J{r},2)",K_f),
      (f"=SUMIFS({XJ}!$Q$4:$Q$47,{XJ}!$B$4:$B$47,A{r})",L_f),
      (f"=ROUND(1-I{r}/L{r},6)",M_f),
      (f'=IF(M{r}>0.15,"超授权上限",IF(M{r}>0.10,"销售总监+财务总监复核",IF(M{r}>0.05,"销售总监终审","销售经理终审")))',c["tier"]),
      (f"=VLOOKUP(B{r},{CU},4,FALSE)",O_f),
      (f"=VLOOKUP(B{r},{CU},5,FALSE)",P_f),
      (f"=O{r}-P{r}",Q_f),
      (f"=ROUND(K{r}*(1-G{r}),2)",R_f),
      (f"=P{r}+R{r}",S_f),
      (f"=MAX(S{r}-O{r},0)",T_f),
      (f"=MAX(G{r},ROUND((K{r}-Q{r})/K{r},6))",U_f),
      (f'=IF(F{r}>90,"需信用管理员复核","—")',"需信用管理员复核" if q["credit_days"]>90 else "—"),
      (f"=IF(M{r}<=0.15,\"通过\",\"不通过\")","通过" if c["g1"] else "不通过"),
      (f'=IF(COUNTIFS({XJ}!$B$4:$B$47,A{r},{XJ}!$V$4:$V$47,"不通过")=0,"通过",IF(SUMIFS({XJ}!$Y$4:$Y$47,{XJ}!$B$4:$B$47,A{r})/I{r}>0.30,"不通过","需修订"))',c["g2"]),
      (f'=IF(S{r}<=O{r},"通过",IF(U{r}<=0.60,"有条件通过","不通过"))',c["g3"]),
      (f'=IF(ABS(K{r}-ROUND(I{r}*J{r},2))<0.005,"通过","不通过")',"通过"),
      (f'=COUNTIFS({XJ}!$B$4:$B$47,A{r},{XJ}!$V$4:$V$47,"不通过")',AA_f),
      (f'=SUMIFS({XJ}!$X$4:$X$47,{XJ}!$B$4:$B$47,A{r})',AB_f),
      (f"=ROUND(AB{r}/I{r},6)",AC_f),
      (f'=SUMIFS({XJ}!$Y$4:$Y$47,{XJ}!$B$4:$B$47,A{r})',AD_f),
      (f"=ROUND(AD{r}/I{r},6)",AE_f),
      (f'=IF(OR(W{r}="不通过",X{r}="不通过",Y{r}="不通过"),"驳回",IF(OR(X{r}="需修订",Y{r}="有条件通过"),"有条件通过","通过"))',c["conclusion"]),
      (f'=IF(AF{r}="通过","无",IF(W{r}="不通过","折扣率超15%授权上限",IF(X{r}="不通过","行级毛利不达标金额占比超30%",IF(Y{r}="不通过","信用敞口所需预付超60%上限",IF(X{r}="需修订","不达标行需剔除/提价/客户加量后重报","预付比例须提高至所需预付比例以上")))))&IF(AND(AF{r}<>"通过",F{r}>90),"；账期超90天需信用管理员复核","")',cond_exp),
      (f'=IF(AF{r}="驳回","销售经理退回·销售代表修改重报",IF(AF{r}="有条件通过","销售经理初审→条件确认→",""))&IF(AF{r}="驳回","",IF(M{r}>0.10,"销售总监+财务总监复核",IF(M{r}>0.05,"销售总监终审","销售经理终审")))&IF(AND(AF{r}<>"驳回",K{r}>20000000),"→总经理办会签","")&IF(AND(AF{r}<>"驳回",F{r}>90),"→信用管理员复核","")',path_exp),
      (f'=IF(AF{r}="驳回",3,IF(AF{r}="有条件通过",8,IF(M{r}>0.10,7,IF(M{r}>0.05,5,4))))+IF(AND(AF{r}<>"驳回",K{r}>20000000),2,0)',float(c["sla"])),
      (f"='审批结论总览'!$B$3+AI{r}",to_excel(c["due"])),
      (f'=IF(AF{r}="驳回",1,IF(AF{r}="有条件通过",2,3))',float(c["priority"]))]
    q_rows.append(row)
fmts={5:"yyyy-mm-dd",7:PCT2,9:RATE4,10:NUM2,11:NUM2,12:NUM2,13:PCT6,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:PCT6,26:INT,27:NUM2,28:PCT6,29:NUM2,30:PCT6,35:INT,36:"yyyy-mm-dd",37:INT}
ws=sheet_table(wb,"报价单逐项核验",f"{ENTITY} · 5份报价单逐项核验（四项门禁+结论路径）",q_headers,q_rows,
 [10,10,20,8,12,10,10,10,14,10,16,16,10,16,14,14,14,14,14,12,12,14,12,12,12,12,12,12,14,14,12,56,60,10,12,10,10],fmts,
 ["折扣率=1-外币金额/标准价金额；信用敞口增量=报价CNY×(1-预付)；敞口合计=当前敞口+增量；所需预付=max(现预付,1-(额度-当前敞口)/报价CNY)。"])

# Sheet5 条款权限核验
ws=sheet_table(wb,"条款权限核验",f"{ENTITY} · 报价条款权限核验",["报价单号","币种","报价金额CNY","折扣率","折扣档位","折扣权限判定","账期天数","账期判定","预付比例","金额档位","权限核验结论","审批层级要求"],
 [[qid,(f"={ZJ}!D{4+i}",c["q"]["currency"]),(f"={ZJ}!K{4+i}",float(c["cny"])),(f"={ZJ}!M{4+i}",xl_round(1-float(c["foreign"])/float(c["list_total"]),6)),(f"={ZJ}!N{4+i}",c["tier"]),(f"={ZJ}!W{4+i}","通过" if c["g1"] else "不通过"),(f"={ZJ}!F{4+i}",float(c["q"]["credit_days"])),(f"=IF(G{4+i}>90,\"超信用复核线\",\"标准\")","超信用复核线" if c["q"]["credit_days"]>90 else "标准"),(f"={ZJ}!G{4+i}",float(c["q"]["prepay"])),(f"=IF(C{4+i}>20000000,\"超2000万会签线\",\"标准\")","超2000万会签线" if c["cny"]>AMOUNT_SIGNOFF else "标准"),(f"=IF(F{4+i}=\"不通过\",\"超授权上限\",\"权限内\")","超授权上限" if not c["g1"] else "权限内"),
   (f'=IF(F{4+i}="不通过","不进入审批",IF(D{4+i}<=0.05,"销售经理审批",IF(D{4+i}<=0.10,"销售总监审批","销售总监+财务总监复核")))&IF(AND(F{4+i}="通过",C{4+i}>20000000),"→总经理办会签","")&IF(AND(F{4+i}="通过",G{4+i}>90),"→信用管理员复核","")',
    ("不进入审批" if not c["g1"] else (("销售经理审批" if c["disc_rate"]<=D("0.05") else ("销售总监审批" if c["disc_rate"]<=D("0.10") else "销售总监+财务总监复核")) + ("→总经理办会签" if c["cny"]>AMOUNT_SIGNOFF else "") + ("→信用管理员复核" if c["q"]["credit_days"]>90 else ""))))]
  for i,qid in enumerate(QORDER) for c in [QUOTE_CALC[qid]]],
 [10,8,14,10,16,12,10,14,10,14,14,52],{3:NUM2,4:PCT6,6:INT,9:PCT2},
 ["折扣权限判定=加权折扣率≤15%；审批层级要求按折扣档+金额会签+账期复核合成；驳回报价单不进入审批。"])

# Sheet6 信用敞口测算
ws=sheet_table(wb,"信用敞口测算",f"{ENTITY} · 信用敞口与预付测算",["报价单号","客户ID","客户名称","信用等级","信用额度CNY","当前敞口CNY","信用余量","本单报价CNY","预付比例","信用敞口增量","敞口合计","敞口缺口","所需预付比例","信用判定","信用备注"],
 [[qid,(f"={ZJ}!B{4+i}",c["cust"]["cust_id"]),(f"={ZJ}!C{4+i}",c["cust"]["cust_name"]),(f"=VLOOKUP(B{4+i},{CU},3,FALSE)",c["cust"]["rating"]),(f"={ZJ}!O{4+i}",float(c["cust"]["limit"])),(f"={ZJ}!P{4+i}",float(c["cust"]["exposure"])),(f"={ZJ}!Q{4+i}",float(c["headroom"])),(f"={ZJ}!K{4+i}",float(c["cny"])),(f"={ZJ}!G{4+i}",float(c["q"]["prepay"])),(f"={ZJ}!R{4+i}",float(c["increment"])),(f"={ZJ}!S{4+i}",float(c["exposure_total"])),(f"={ZJ}!T{4+i}",float(c["exposure_total"]-c["cust"]["limit"] if c["exposure_total"]>c["cust"]["limit"] else Decimal("0"))),(f"={ZJ}!U{4+i}",xl_round(max(float(c["q"]["prepay"]),(float(c["cny"])-float(c["headroom"]))/float(c["cny"])),6)),(f"={ZJ}!Y{4+i}",c["g3"]),(f"=IF(N{4+i}=\"通过\",\"敞口可控\",IF(N{4+i}=\"有条件通过\",\"需提高预付比例至所需水平\",\"敞口不可行\"))","敞口可控" if c["g3"]=="通过" else ("需提高预付比例至所需水平" if c["g3"]=="有条件通过" else "敞口不可行"))]
  for i,qid in enumerate(QORDER) for c in [QUOTE_CALC[qid]]],
 [10,10,20,10,14,14,14,14,10,14,14,12,12,10,24],
 {5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:PCT2,10:NUM2,11:NUM2,12:NUM2,13:PCT6},
 ["信用敞口增量=报价CNY×(1-预付)；敞口合计=当前敞口+增量；所需预付=max(现预付,1-(额度-当前敞口)/报价CNY)；>60%判定不可行。"])

# Sheet7 审批路径与队列
ws=sheet_table(wb,"审批路径与队列",f"{ENTITY} · 审批路径与执行队列",["报价单号","客户名称","币种","报价金额CNY","折扣率","最终结论","条件项","审批路径","SLA天数","处理截止日","优先级","复核标记"],
 [[qid,(f"={ZJ}!C{4+i}",c["cust"]["cust_name"]),(f"={ZJ}!D{4+i}",c["q"]["currency"]),(f"={ZJ}!K{4+i}",float(c["cny"])),(f"={ZJ}!M{4+i}",xl_round(1-float(c["foreign"])/float(c["list_total"]),6)),(f"={ZJ}!AF{4+i}",c["conclusion"]),(f"={ZJ}!AG{4+i}",c["cond"]),(f"={ZJ}!AH{4+i}",c["path"]),(f"={ZJ}!AI{4+i}",float(c["sla"])),(f"={ZJ}!AJ{4+i}",to_excel(c["due"])),(f"={ZJ}!AK{4+i}",float(c["priority"])),(f"={ZJ}!V{4+i}","需信用管理员复核" if c["q"]["credit_days"]>90 else "—")]
  for i,qid in enumerate(QORDER) for c in [QUOTE_CALC[qid]]],
 [10,20,8,14,10,12,52,56,10,12,10,16],{4:NUM2,5:PCT6,9:INT,10:"yyyy-mm-dd",11:INT},
 ["驳回退回修改；有条件通过先条件确认再按折扣档终审；金额>2000万CNY加挂总经理办会签；账期>90天加挂信用管理员复核。"])
put(ws,11,1,"结论分布",bold=True); ws.merge_cells("A11:D11")
for j,h in enumerate(["结论","数量","占比","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
for i,s in enumerate(["通过","有条件通过","驳回"]):
    r=13+i; put(ws,r,1,s); put(ws,r,2,(f'=COUNTIF($F$4:$F$8,A{r})',CNT[s]),fmt=INT); put(ws,r,3,(f'=B{r}/5',CNT[s]/5),fmt=PCT6); put(ws,r,4,{"通过":"三门禁全通过","有条件通过":"需修订或需预付","驳回":"任一门禁不通过"}[s])
put(ws,16,1,"合计",bold=True); put(ws,16,2,("=SUM(B13:B15)",5),fmt=INT,bold=True); put(ws,16,3,("=SUM(C13:C15)",1.0),fmt=PCT6,bold=True)

# Sheet8 统计闭合
ws=wb.create_sheet("统计闭合")
ws.cell(1,1,f"{ENTITY} · 统计闭合校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("报价单数",f"=COUNTA({ZJ}!A4:A8)",5,"=5",5,"5份报价单全覆盖"),
 ("SKU报价行数",f"=COUNTA({XJ}!A4:A47)",44,"=44",44,"44行明细全覆盖"),
 ("行级通过行数",f'=COUNTIF({XJ}!V4:V47,"通过")',PASS_LINES,"=41",41,"MOQ且毛利双达标"),
 ("行级不通过行数",f'=COUNTIF({XJ}!V4:V47,"不通过")',FAIL_LINES,"=3",3,"MOQ或毛利不达标"),
 ("MOQ不足行数",f'=COUNTIF({XJ}!T4:T47,"不足")',MOQ_FAIL,"=2",2,"L-022/L-024"),
 ("毛利不足行数",f'=COUNTIF({XJ}!U4:U47,"不足")',MARGIN_FAIL,"=1",1,"L-026"),
 ("双不达标行数",f'=COUNTIF({XJ}!W4:W47,"MOQ与毛利双不达标")',BOTH_FAIL,"=0",0,"无双失败行"),
 ("结论-通过",f'=COUNTIF({ZJ}!AF4:AF8,"通过")',1,"=1",1,"Q-01"),
 ("结论-有条件通过",f'=COUNTIF({ZJ}!AF4:AF8,"有条件通过")',2,"=2",2,"Q-02/Q-03"),
 ("结论-驳回",f'=COUNTIF({ZJ}!AF4:AF8,"驳回")',2,"=2",2,"Q-04/Q-05"),
 ("USD报价单数",f'=COUNTIF({ZJ}!D4:D8,"USD")',3,"=3",3,"分币种计数"),
 ("EUR报价单数",f'=COUNTIF({ZJ}!D4:D8,"EUR")',2,"=2",2,"分币种计数"),
 ("折扣超授权报价单",f'=COUNTIF({ZJ}!W4:W8,"不通过")',DISC_FAIL,"=1",1,"Q-05"),
 ("行级需修订报价单",f'=COUNTIF({ZJ}!X4:X8,"需修订")',ROW_REVISION,"=1",1,"Q-03"),
 ("信用超限报价单",f'=COUNTIF({ZJ}!Y4:Y8,"不通过")',CREDIT_FAIL,"=1",1,"Q-04"),
 ("信用需预付报价单",f'=COUNTIF({ZJ}!Y4:Y8,"有条件通过")',CREDIT_COND,"=1",1,"Q-02"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks):
    r=i+4
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=INT); put(ws,r,3,(rf,rv),fmt=INT)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0),fmt=INT); put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
put(ws,22,1,"金额勾稽校验",bold=True); ws.merge_cells("A22:F22")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
mchecks=[
 ("USD外币合计",f'=SUMIF({ZJ}!D4:D8,"USD",{ZJ}!I4:I8)',float(FOREIGN['USD']),f"={FOREIGN['USD']}",float(FOREIGN['USD']),"分币种不混算"),
 ("USD折CNY合计",f'=SUMIF({ZJ}!D4:D8,"USD",{ZJ}!K4:K8)',float(CNY_BY_CUR['USD']),f"={CNY_BY_CUR['USD']}",float(CNY_BY_CUR['USD']),"USD×7.15"),
 ("EUR外币合计",f'=SUMIF({ZJ}!D4:D8,"EUR",{ZJ}!I4:I8)',float(FOREIGN['EUR']),f"={FOREIGN['EUR']}",float(FOREIGN['EUR']),"分币种不混算"),
 ("EUR折CNY合计",f'=SUMIF({ZJ}!D4:D8,"EUR",{ZJ}!K4:K8)',float(CNY_BY_CUR['EUR']),f"={CNY_BY_CUR['EUR']}",float(CNY_BY_CUR['EUR']),"EUR×7.82"),
 ("批次CNY总额",f"=SUM({ZJ}!K4:K8)",float(BATCH_CNY),f"={BATCH_CNY}",float(BATCH_CNY),"两币种CNY合计"),
 ("USD折算差",f'=ROUND(SUMIF({ZJ}!D4:D8,"USD",{ZJ}!I4:I8)*7.15-SUMIF({ZJ}!D4:D8,"USD",{ZJ}!K4:K8),2)',0.0,"=0",0.0,"外币×汇率-CNY合计"),
 ("EUR折算差",f'=ROUND(SUMIF({ZJ}!D4:D8,"EUR",{ZJ}!I4:I8)*7.82-SUMIF({ZJ}!D4:D8,"EUR",{ZJ}!K4:K8),2)',0.0,"=0",0.0,"外币×汇率-CNY合计"),
 ("批次币种勾稽",f"=ROUND(B25+B27-B28,2)",0.0,"=0",0.0,"USD_CNY+EUR_CNY-批次CNY"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(mchecks):
    r=i+24
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0),fmt=NUM2); put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
put(ws,34,1,"SKU使用统计",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["SKU","被引用行数","品类","毛利底线"],1): put(ws,35,j,h,bold=True,fill=HDR)
sku_use=[sum(1 for l in LINE_CALC if l["sku"]==s[0]) for s in SKUS]
for i,s in enumerate(SKUS):
    r=36+i
    put(ws,r,1,s[0]); put(ws,r,2,(f'=COUNTIF({XJ}!$C$4:$C$47,A{r})',float(sku_use[i])),fmt=INT); put(ws,r,3,s[1]); put(ws,r,4,float(SKU_MAP[s[0]]["floor"]),fmt=PCT6)
put(ws,49,1,"SKU引用合计",bold=True); put(ws,49,2,(f"=SUM(B36:B47)",float(sum(sku_use))),fmt=INT,bold=True); put(ws,49,3,"12个SKU全部至少被1行引用",)
put(ws,51,1,"统计指标",bold=True); ws.merge_cells("A51:D51")
for j,h in enumerate(["指标","数值","口径","说明"],1): put(ws,52,j,h,bold=True,fill=HDR)
stat_rows=[
 ("报价单折扣率均值",f"=AVERAGE({ZJ}!M4:M8)",DISC_MEAN_F,PCT6,"5份报价单加权折扣率算术平均"),
 ("报价单折扣率样本标准差",f"=_xlfn.STDEV.S({ZJ}!M4:M8)",DISC_STDEV_F,PCT6,"样本标准差n-1"),
 ("行毛利率均值",f"=AVERAGE({XJ}!S4:S47)",sum(xl_round((float(l["price"])-float(l["cost"]))/float(l["price"]),6) for l in LINE_CALC)/len(LINE_CALC),PCT6,"44行行毛利率算术平均"),
 ("行折扣率均值",f"=AVERAGE({XJ}!R4:R47)",sum(xl_round(1-float(l["price"])/float(l["listp"]),6) for l in LINE_CALC)/len(LINE_CALC),PCT6,"44行行折扣率算术平均"),
 ("批次信用敞口合计",f"=SUM({ZJ}!S4:S8)",float(sum((c["exposure_total"] for c in QCALC),Decimal('0.00'))),NUM2,"5份报价单敞口合计CNY"),
 ("批次所需预付缺口",f"=SUM({ZJ}!T4:T8)",float(sum((c["exposure_total"]-c["cust"]["limit"] if c["exposure_total"]>c["cust"]["limit"] else Decimal('0') for c in QCALC),Decimal('0.00'))),NUM2,"敞口超限缺口合计CNY"),
]
for i,(name,lf,lv,fmt,note) in enumerate(stat_rows):
    r=53+i
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=fmt); put(ws,r,3,note)
autowidth(ws,[22,16,16,12,10,56]); wrap_all(ws,1)

# Sheet9 核验说明（规则+源数据快照）
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:V1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("核验顺序","条款权限→SKU行级→双币种折算→信用敞口→审批结论与路径"),
 ("折扣率口径","报价单折扣率=1-Σ报价金额/Σ标准价金额，按报价币种计算；>15%超授权上限驳回"),
 ("行级口径","数量≥MOQ且行毛利率≥品类底线为达标；毛利不达标金额占比>30%行级判不通过"),
 ("折算口径","USD/EUR分币种按固定汇率折CNY，不混算；分币种与批次两级勾稽差=0"),
 ("信用口径","敞口合计=当前敞口+报价CNY×(1-预付)；所需预付>60%判定不可行"),
 ("结论优先级","驳回>有条件通过>通过；账期>90天与金额>2000万CNY只加挂审批环节不改结论"),
 ("金额精度","Decimal+ROUND_HALF_UP保留2位；百分比0.000000%六位小数"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"源数据快照·报价单头（附件02只读镜像）").font=TF; ws.merge_cells("A15:I15")
qhead=["报价单号","客户ID","客户名称","币种","报价日期","账期天数","预付比例","销售员","报价备注"]
for j,h in enumerate(qhead,1): put(ws,16,j,h,bold=True,fill=HDR)
for i,q in enumerate(QUOTE_MAP.values()):
    r=17+i
    vals=[q["qid"],q["cust_id"],q["cust_name"],q["currency"],q["qdate"],q["credit_days"],float(q["prepay"]),q["salesman"],q["note"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==5 else PCT2 if j==7 else INT if j==6 else None)
ws.cell(23,1,"源数据快照·SKU主数据（附件04只读镜像）").font=TF; ws.merge_cells("A23:J23")
skuh=["SKU","品类","规格","单位","MOQ(箱)","USD成本价","USD标准价","EUR成本价","EUR标准价","毛利底线"]
for j,h in enumerate(skuh,1): put(ws,24,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS):
    r=25+i; sku=SKU_MAP[s[0]]
    vals=[s[0],s[1],s[2],s[3],s[4],float(sku["usd_cost"]),float(sku["usd_list"]),float(sku["eur_cost"]),float(sku["eur_list"]),float(sku["floor"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==5 else NUM2 if 6<=j<=9 else PCT6 if j==10 else None)
ws.cell(38,1,"源数据快照·客户信用（附件05只读镜像）").font=TF; ws.merge_cells("A38:G38")
custh=["客户ID","客户名称","信用等级","信用额度(CNY)","当前敞口(CNY)","历史逾期次数","信用备注"]
for j,h in enumerate(custh,1): put(ws,39,j,h,bold=True,fill=HDR)
for i,c in enumerate(CUST_MAP.values()):
    r=40+i
    vals=[c["cust_id"],c["cust_name"],c["rating"],float(c["limit"]),float(c["exposure"]),c["overdue"],c["note"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt='#,##0' if j in (4,5) else INT if j==6 else None)
ws.cell(46,1,"源数据快照·汇率与阈值（附件01只读镜像）").font=TF; ws.merge_cells("A46:D46")
for j,h in enumerate(["币种/项目","数值","单位","说明"],1): put(ws,47,j,h,bold=True,fill=HDR)
rate_rows=[
 ("USD",float(FX["USD"]),"CNY/USD","批次固定折算率（卖出价）",RATE4),
 ("EUR",float(FX["EUR"]),"CNY/EUR","批次固定折算率（卖出价）",RATE4),
 ("折扣权限上限",float(DISC_CAP),"—","加权折扣率上限，超过即超授权",PCT6),
 ("信用预付上限",float(PREPAY_CAP),"—","所需预付比例上限，超过即信用不可行",PCT6),
 ("账期信用复核线",CREDIT_REVIEW_DAYS,"天","账期超过即加挂信用管理员复核",INT),
 ("金额会签线",float(AMOUNT_SIGNOFF),"CNY元","报价CNY金额超过即加挂总经理办会签",NUM2),
]
for i,(a,b,unit,desc,fmt) in enumerate(rate_rows):
    r=48+i
    put(ws,r,1,a); put(ws,r,2,b,fmt=fmt); put(ws,r,3,unit); put(ws,r,4,desc)
autowidth(ws,[22,30,16,14,14,14,14,14,14,14,14,14,14,14,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="大客户报价审批核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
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
# Recompute final decisions from read-back evidence fields.
detail=wv["报价单逐项核验"]
for idx,c in enumerate(QCALC,4):
    disc=detail.cell(idx,13).value; g1=detail.cell(idx,23).value; g2=detail.cell(idx,24).value; g3=detail.cell(idx,25).value
    expected="驳回" if (g1=="不通过" or g2=="不通过" or g3=="不通过") else ("有条件通过" if (g2=="需修订" or g3=="有条件通过") else "通过")
    assert expected == detail.cell(idx,32).value,(idx,expected,detail.cell(idx,32).value)
assert sum(wv["统计闭合"].cell(r,5).value=="通过" for r in range(4,20)) == 16
assert sum(wv["统计闭合"].cell(r,5).value=="通过" for r in range(24,32)) == 8
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={s:"、".join(c["q"]["qid"] for c in QCALC if c["conclusion"]==s) for s in ("通过","有条件通过","驳回")}
CLOSURE_DIFFS={
 "quote_count":sum(CNT.values())-len(QCALC),
 "line_count":PASS_LINES+FAIL_LINES-len(LINE_CALC),
 "line_fail_split":FAIL_LINES-(MOQ_FAIL+MARGIN_FAIL-BOTH_FAIL),
 "currency_split":sum(1 for c in QCALC if c["q"]["currency"]=="USD")+sum(1 for c in QCALC if c["q"]["currency"]=="EUR")-len(QCALC),
 "foreign_usd":FOREIGN["USD"]-sum((c["foreign"] for c in QCALC if c["q"]["currency"]=="USD"),Decimal("0.00")),
 "foreign_eur":FOREIGN["EUR"]-sum((c["foreign"] for c in QCALC if c["q"]["currency"]=="EUR"),Decimal("0.00")),
 "cny_batch":BATCH_CNY-sum((c["cny"] for c in QCALC),Decimal("0.00")),
 "cny_currency_bridge":CNY_BY_CUR["USD"]+CNY_BY_CUR["EUR"]-BATCH_CNY,
 "sku_usage":sum(sku_use)-len(LINE_CALC),
}
assert all(v == 0 or float(v)==0.0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "quote_total":len(QCALC),"line_total":len(LINE_CALC),"sku_total":len(SKUS),"customer_total":len(CUST_MAP),
 "result_counts":{s:CNT[s] for s in ("通过","有条件通过","驳回")},"result_ids":{s:ids_text[s].split("、") for s in ("通过","有条件通过","驳回")},
 "result_pct6":{s:pct6(D(CNT[s])/D(len(QCALC))) for s in ("通过","有条件通过","驳回")},
 "gate_counts":{"g1_pass":sum(1 for c in QCALC if c["g1"]),"g1_fail":DISC_FAIL,
   "g2_pass":sum(1 for c in QCALC if c["g2"]=="通过"),"g2_revision":ROW_REVISION,"g2_fail":sum(1 for c in QCALC if c["g2"]=="不通过"),
   "g3_pass":sum(1 for c in QCALC if c["g3"]=="通过"),"g3_conditional":CREDIT_COND,"g3_fail":CREDIT_FAIL},
 "line_pass_total":PASS_LINES,"line_fail_total":FAIL_LINES,"moq_fail_lines":MOQ_FAIL,"margin_fail_lines":MARGIN_FAIL,"both_fail_lines":BOTH_FAIL,
 "fail_line_ids":[l["lid"] for l in LINE_CALC if not l["passed"]],"fail_types":[l["fail_type"] for l in LINE_CALC if not l["passed"]],
 "foreign_usd_total":float(FOREIGN["USD"]),"foreign_eur_total":float(FOREIGN["EUR"]),
 "cny_usd_total":float(CNY_BY_CUR["USD"]),"cny_eur_total":float(CNY_BY_CUR["EUR"]),"batch_cny_total":float(BATCH_CNY),
 "discount_rates_pct6":[pct6(x) for x in DISC_CELLS],"discount_mean":DISC_MEAN_F,"discount_stdev":DISC_STDEV_F,
 "credit_exposure_totals":[float(c["exposure_total"]) for c in QCALC],"credit_increment_totals":[float(c["increment"]) for c in QCALC],
 "required_prepay_pct6":[pct6(x) for x in REQUIRED_PREPAY_CELLS],
 "sla_days":[c["sla"] for c in QCALC],"due_dates":[c["due"].isoformat() for c in QCALC],
 "sku_usage_counts":{s[0]:sku_use[i] for i,s in enumerate(SKUS)},
}
CLOSURE_DIFFS={k:float(v) for k,v in CLOSURE_DIFFS.items()}
assert all(v == 0.0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc,roles,ability_options=SKILL_DESC,ROLES,ABILITY_OPTIONS
prompt=f"""你是{COMPANY}报价专员。2026-12-15为2026年12月大客户报价审批批次基准日，需对5份大客户报价单完成审批前核验并输出《大客户报价审批核验报告.xlsx》，供销售经理、销售总监、财务法务专员与信用管理员分级审批使用。

现提供：附件01报价审批任务书与规则（权限矩阵、USD/EUR固定折算率、品类毛利底线、信用敞口口径、审批路径与SLA）；附件02客户报价单主数据（5份报价单的币种、账期、预付比例、销售员）；附件03 SKU报价明细台账（44行报价明细，含数量与报价单价）；附件04 SKU主数据与毛利底线（12个SKU的成本价、标准价、MOQ与品类毛利底线）；附件05客户信用台账（5家客户的信用额度、当前敞口与逾期记录）。

请完成：①报价条款权限核验——按加权折扣率判定权限档位（≤5%销售经理/5%~10%销售总监/10%~15%销售总监+财务复核/>15%超授权上限），核验账期是否超90天信用复核线、报价CNY金额是否超2000万元会签线；②SKU行级MOQ与毛利核验——逐行核验订购数量≥MOQ、行毛利率≥品类底线，识别MOQ不足与毛利不足行及失败类型；③双币种金额折算——USD/EUR报价分币种折算为CNY，汇率按附件01固定汇率，分币种汇总不得混算；④信用敞口与预付测算——按当前敞口+报价CNY金额×(1-预付比例)测算敞口，超额度时计算所需预付比例，>60%判定不可行；⑤审批结论与路径输出——按权限/行级/信用三项门禁判定通过、有条件通过或驳回，输出审批路径、SLA与处理截止日，并完成计数、币种折算、信用敞口和结论分布勾稽。

注意：本题只做审批前核验与路径判定，不核算税费、物流与返利结算，不执行报价单发出或权限变更。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；5份报价单、44行明细、12个SKU、5家客户的计数必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《大客户报价审批核验报告》目标结论
（{ENTITY} · 2026年12月大客户报价审批批次 · 基准日2026-12-15）

一、总体结论
5份报价单、44行SKU明细完成四项门禁核验。最终结论为通过1家（Q-01）、有条件通过2家（Q-02/Q-03）、驳回2家（Q-04/Q-05）。批次报价金额折CNY合计81746532.00元，其中USD报价7526800.00美元折53816620.00元、EUR报价3571600.00欧元折27929912.00元，分币种与批次勾稽差均为0。

二、条款权限核验
5份报价单加权折扣率分别为3.388100%/10.286800%/5.063600%/2.344200%/15.375700%。Q-05折扣率15.375700%超15%授权上限，G1不通过直接驳回；Q-02折扣率10.286800%落入10%~15%档，终审需销售总监+财务总监复核。Q-04账期120天超90天复核线，Q-01金额25566970.00元超2000万元会签线，均触发加挂审批环节但不改变结论。

三、SKU行级核验
44行明细中41行通过、3行不通过：Q-03的L-022（WP-80数量700箱<MOQ800箱）与L-024（WB-60数量500箱<MOQ600箱）为MOQ不足，L-026（CR-50单价360.00美元毛利率33.333300%<护肤霜底线35%）为毛利不足；失败类型无双不达标行。Q-03毛利不达标金额占比5.052900%未超30%驳回线，行级判需修订。

四、双币种折算
USD汇率7.15、EUR汇率7.82。USD三份报价外币合计7526800.00美元折53816620.00元，EUR两份报价外币合计3571600.00欧元折27929912.00元；分币种汇总与批次CNY总额81746532.00元勾稽差0，未混算。

五、信用敞口与预付测算
Q-02敞口合计24078707.20元超信用额度20000000.00元，所需预付比例55.940900%≤60%判有条件通过（须由20%提高至不低于55.940900%）；Q-04敞口合计31594298.80元超额度18000000.00元，所需预付比例96.984600%>60%判信用不可行驳回；Q-01/Q-03/Q-05敞口均在额度内通过。

六、审批结论与路径
Q-01通过：销售经理终审→总经理办会签，SLA 6天，截止2026-12-21；Q-02有条件通过：销售经理初审→条件确认→销售总监+财务总监复核，SLA 8天，截止2026-12-23；Q-03有条件通过：销售经理初审→条件确认→销售总监终审，SLA 8天，截止2026-12-23；Q-04驳回：销售经理退回·销售代表修改重报，SLA 3天，截止2026-12-18；Q-05驳回：同上，SLA 3天，截止2026-12-18。三类互斥结论合计5家，占比20.000000%/40.000000%/40.000000%。

七、交付要求
交付物须保留5份报价单逐项四项门禁、44行SKU级判定、分币种折算勾稽、信用敞口桥接、审批路径与执行队列；校验表须闭合5份报价单、44行明细、12个SKU全覆盖、两币种折算差与批次勾稽差均为0，所有金额2位小数、百分比6位小数。"""

steps=[
 "锁定口径：以2026-12-15为审批基准日，USD→CNY 7.15、EUR→CNY 7.82固定汇率、15%折扣授权上限、60%预付上限、90天账期复核线、2000万元会签线以附件01为准。",
 "复算折扣率：逐份报价单汇总外币报价金额与标准价金额，按1-Σ报价/Σ标准价计算加权折扣率并判定权限档位，识别超授权上限报价单。",
 "逐行核验SKU：按报价单币种取USD或EUR成本价与标准价，逐行复算数量≥MOQ、行毛利率≥品类底线，输出行判定与失败类型。",
 "分币种折算：USD/EUR分别按固定汇率折CNY，分币种汇总后与批次CNY总额勾稽，禁止混算。",
 "测算信用敞口：按当前敞口+报价CNY×(1-预付)计算敞口合计，超限时求所需预付比例并按60%上限判定。",
 "输出结论与路径：按权限/行级/信用门禁判定通过、有条件通过或驳回，合成审批路径、SLA与截止日，完成全部计数与金额勾稽。",
]

rubrics=[
 ["报价条款权限核验完整且口径正确","5份报价单均须完成折扣率复算与档位判定，共5项权限核验；折扣率=1-Σ报价金额/Σ标准价金额，按报价币种计算","折扣权限决定审批层级与是否驳回，加权口径避免被单行低价误导","附件01权限规则、附件02报价单主数据、交付物条款权限核验/报价单逐项核验","折扣率为3.388100%/10.286800%/5.063600%/2.344200%/15.375700%；Q-05超15%上限驳回；容差±0.000001","允许调整列顺序，但每份报价单的折扣率、档位与权限结论必须可追溯","只看单行最低价或用算术平均代替加权折扣率——权限核验错误"],
 ["SKU行级MOQ与毛利核验完整正确","44行明细均须逐行判定，共44项；数量≥MOQ且行毛利率≥品类底线为达标；不通过3行：L-022/L-024 MOQ不足、L-026毛利不足","行级核验是毛利与履约底线，逐行判定决定需修订行与失败类型","附件03 SKU明细、附件04 SKU主数据、交付物SKU行级核验","通过41行、不通过3行；MOQ不足2行、毛利不足1行、双不达标0行；容差±0行","允许合并展示，但每行SKU、数量、单价、成本、底线与判定必须可复算","漏行、把MOQ不足当毛利不足或反之——行级核验失败"],
 ["双币种金额折算正确且分币种不混算","USD/EUR分别按7.15/7.82折CNY，分币种汇总后与批次总额勾稽；USD外币7526800.00美元折53816620.00元，EUR外币3571600.00欧元折27929912.00元","双币种折算必须分币种进行，混算会导致汇率适用错误","附件01汇率、附件02币种、交付物币种折算复算/统计闭合","批次CNY总额81746532.00元；USD_CNY+EUR_CNY=批次CNY；折算差=0；金额容差±0.01","允许增加逐行折算列，但币种维度与汇率必须与附件01一致","先把USD与EUR金额相加再统一折算、或用错误汇率——折算错误"],
 ["信用敞口与预付测算正确","敞口合计=当前敞口+报价CNY×(1-预付比例)；Q-02敞口24078707.20元超额度需预付55.940900%；Q-04敞口31594298.80元超额度需预付96.984600%>60%不可行","信用敞口决定能否放行及所需预付比例，测算必须按CNY口径","附件05客户信用台账、交付物信用敞口测算/报价单逐项核验","Q-02所需预付55.940900%判有条件通过；Q-04所需预付96.984600%判不通过；其余3家通过；容差±0.000001","允许把预付条件写成区间，但所需预付比例数值必须正确","漏算预付抵减、用外币敞口直接比CNY额度或忽略当前敞口——信用测算错误"],
 ["审批结论判定正确且互斥","通过1家Q-01、有条件通过2家Q-02/Q-03、驳回2家Q-04/Q-05；任一门禁不通过即驳回，需修订或需预付即有条件通过","结论是多门禁合成结果，互斥分类决定后续审批流向","交付物报价单逐项核验/审批路径与队列","分布1/2/2合计5家；占比20.000000%/40.000000%/40.000000%；容差±0家","允许调整判定顺序表述，但最终五家结论必须与门禁结果一致","先判结论再倒推门禁、或把有条件通过当通过——结论错误"],
 ["审批路径与SLA输出正确","Q-01销售经理终审→总经理办会签（金额超2000万）；Q-02初审→条件确认→销售总监+财务总监复核；Q-03初审→条件确认→销售总监终审；Q-04/Q-05退回修改；SLA为6/8/8/3/3天，截止日=基准日+SLA","审批路径由折扣档、金额会签、账期复核与结论类型合成","交付物审批路径与队列/报价单逐项核验","路径文本与SLA天数须与规则一致；截止日2026-12-18/21/23；容差±0天","允许合并同类路径表述，但加挂环节与终审人不得缺失","驳回仍给审批路径、漏掉总经理办会签或财务复核环节——路径错误"],
 ["行级失败定位与修订条件正确","Q-03三行失败须定位到行ID与SKU：L-022/L-024客户加量至MOQ、L-026提价至毛利底线以上或剔除；Q-02条件为预付比例提高至不低于55.940900%；Q-04条件为信用敞口不可行；Q-05条件为折扣率回退至15%以内","修订条件把核验结论转化为可执行动作，避免不达标报价单直接进入审批","交付物报价单逐项核验/审批路径与队列","三行失败ID与类型准确；条件项与门禁结果一一对应；容差±0行","允许给出等价修订方案（如整体重报价），但失败行与原因必须列全","只写材料不齐、不指出具体行ID/SKU或把驳回条件写成可通过——条件失败"],
 ["统计闭合、舍入与精度正确","5份报价单、44行明细、12个SKU全覆盖；通过+不通过=44；分币种与批次金额勾稽差=0；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","审计报告必须可复算，勾稽差和精度直接影响审批与财务可信度","附件05统计口径、交付物统计闭合/币种折算复算","批次CNY81746532.00元；USD折53816620.00、EUR折27929912.00；占比20.000000%/40.000000%/40.000000%；勾稽差0","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["边界判例处理正确","L-035/L-043数量=MOQ边界判达标；Q-02账期=90天不触发复核；Q-05折扣率15.375700%判超授权；Q-02预付20%→所需55.940900%判有条件；Q-04所需96.984600%判不可行","边界值判定是本题区分度核心，阈值含等号与严格大于关系须准确","附件01规则、交付物SKU行级核验/条款权限核验/信用敞口测算","边界判定结果与规则一致；容差±0","允许说明边界口径，但判定结果不得改变","把=MOQ判不足、把=90天判超复核或把15.375700%判权限内——边界错误"],
 ["报价审批治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处理Q-04信用敞口缺口、Q-05折扣回退重报、Q-02提高预付比例至55.940900%以上签约、或将3行不达标SKU纳入下批价格复核","加分项考察把核验底稿转化为审批决策与销售管理改进的能力","交付物审批路径与队列、统计闭合、核验说明","建议必须引用具体报价单、行ID、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或复盘高折扣客户","只复述结论、无数据支撑，或建议绕过权限与信用门禁直接放行——不构成加分"],
]

spec={
 "tid":TID,"s2":"关键客户销售工作流","s3":"提交客户报价审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":ABILITY_PICK,
 "qualification":"8年母婴快消品大客户销售与报价管理经验，主导过多客户多币种报价审批批次；熟悉报价条款权限分级、SKU行级MOQ与毛利底线、USD/EUR双币种折算、信用额度与预付测算、分级审批路径与SLA编排；能够把报价单、SKU明细、客户信用台账转化为可复算、可审计的报价审批核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_报价审批任务书与规则.xlsx；附件02_客户报价单主数据.xlsx；附件03_SKU报价明细台账.xlsx；附件04_SKU主数据与毛利底线.xlsx；附件05_客户信用台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为报价审批核验不是单表金额汇总。附件01固化权限矩阵、固定汇率、品类毛利底线、信用敞口口径、审批路径与SLA；附件02提供5份报价单的币种、账期、预付比例与销售员；附件03提供44行SKU报价明细（数量与报价单价）；附件04提供12个SKU的成本价、标准价、MOQ与毛利底线；附件05提供5家客户的信用额度、当前敞口与逾期记录。缺任一附件，权限档位、行级判定、币种折算、信用测算或审批路径均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"大客户报价审批核验报告.xlsx（deliverables/，9个工作表：审批结论总览/币种折算复算/SKU行级核验/报价单逐项核验/条款权限核验/信用敞口测算/审批路径与队列/统计闭合/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出基准日、汇率、阈值与批次关键数字；币种折算复算保留分币种两级勾稽；SKU行级核验保留44行判定与按报价单汇总；报价单逐项核验给出四项门禁、条件项、路径与SLA；条款权限核验与信用敞口测算分别呈现两项能力的判定依据；审批路径与队列给出执行视图；统计闭合核对计数、金额与SKU覆盖；核验说明保存规则与源数据快照。该底稿是分级审批、条件确认和驳回退回的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"报价专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="报价条款权限核验 \\|\\|\\| SKU行级MOQ与毛利核验 \\|\\|\\| 双币种金额折算 \\|\\|\\| 信用敞口与预付测算 \\|\\|\\| 审批结论与路径输出 [5/5]"
task_md=f'''---
title: 提交客户报价审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 提交客户报价审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 提交客户报价审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵（上海）母婴科技有限公司2026年12月大客户报价审批批次。基准日2026-12-15，对象是5份大客户报价单、44行SKU报价明细，币种为USD与EUR双币种。任务链路为报价条款权限核验→SKU行级MOQ与毛利核验→双币种金额折算→信用敞口与预付测算→审批结论与路径输出→统计勾稽闭合。

## 与同波其他题区隔

- 本题只做**报价审批前核验与路径判定**，不核算税费、物流与返利结算，不执行报价单发出或权限变更。
- 核心证据是权限矩阵、SKU行级MOQ与毛利底线、USD/EUR固定汇率、客户信用额度与敞口、审批路径与SLA规则。
- 结论为通过、有条件通过、驳回三类互斥分类；有条件通过须列明修订或预付条件。
- 场景锚点为大客户报价审批提交，不是销售方案制定、合同状态跟踪或客户主体核验。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 报价单：5份；SKU明细：44行；SKU主数据：12个；客户：5家。
- 最终结论：通过{CNT["通过"]}、有条件通过{CNT["有条件通过"]}、驳回{CNT["驳回"]}，合计{sum(CNT.values())}。
- 折扣率：{stats_core["discount_rates_pct6"][0]}/{stats_core["discount_rates_pct6"][1]}/{stats_core["discount_rates_pct6"][2]}/{stats_core["discount_rates_pct6"][3]}/{stats_core["discount_rates_pct6"][4]}；Q-05超15%授权上限。
- 行级：通过{PASS_LINES}行、不通过{FAIL_LINES}行（MOQ不足{MOQ_FAIL}、毛利不足{MARGIN_FAIL}、双不达标{BOTH_FAIL}）；失败行为{ "、".join(l["lid"] for l in LINE_CALC if not l["passed"]) }。
- 币种：USD外币{FOREIGN["USD"]:.2f}折{CNY_BY_CUR["USD"]:.2f}元、EUR外币{FOREIGN["EUR"]:.2f}折{CNY_BY_CUR["EUR"]:.2f}元；批次CNY{BATCH_CNY:.2f}元，勾稽差0。
- 信用：Q-02所需预付{stats_core["required_prepay_pct6"][1]}判有条件通过；Q-04所需预付{stats_core["required_prepay_pct6"][3]}>60%判不可行驳回。
- SLA：{[c["sla"] for c in QCALC]}天；截止日{[c["due"].isoformat() for c in QCALC]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_报价审批任务书与规则.xlsx、附件02_客户报价单主数据.xlsx、附件03_SKU报价明细台账.xlsx、附件04_SKU主数据与毛利底线.xlsx、附件05_客户信用台账.xlsx
- `deliverables/`（1）：大客户报价审批核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交客户报价审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 提交客户报价审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 提交客户报价审批 |
| 场景 | 大客户报价审批提交：权限核验+MOQ毛利+双币种+信用敞口+审批路径 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：报价条款权限核验、SKU行级MOQ与毛利核验、双币种金额折算、信用敞口与预付测算、审批结论与路径输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 基准日：2026-12-15；汇率：USD→CNY 7.15、EUR→CNY 7.82（批次固定）。
- 对象：5份报价单、44行SKU明细、12个SKU、5家客户。
- 门禁：G1折扣率≤15%；G2行级全通过或毛利不达标占比≤30%；G3敞口合计≤额度或所需预付≤60%；G4折算勾稽差=0。
- 结论：通过1（Q-01）、有条件通过2（Q-02信用/Q-03行级）、驳回2（Q-04信用/Q-05权限）。
- 金额：批次CNY 81746532.00元；USD折53816620.00、EUR折27929912.00。

## 与同波题目的实质区隔

本题是“提交客户报价审批”P1题（组二meta），不进入销售方案制定、合同状态跟踪或客户主体核验。与制定客户销售方案题相比，本题只做报价单审批前核验与路径判定，不产出铺货与回款计划；与跟踪客户合同状态题相比，本题处理的是报价而非已签合同的到期与风险；与核验客户主体信息题相比，本题核验的是报价条款、行级毛利与信用敞口而非主体资质。

## 关键数字（stats.json实算）

- 结论：通过{CNT["通过"]}、有条件通过{CNT["有条件通过"]}、驳回{CNT["驳回"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["quote_count"]}。
- 判例：通过={ids_text["通过"]}；有条件={ids_text["有条件通过"]}；驳回={ids_text["驳回"]}。
- 折扣率：{stats_core["discount_rates_pct6"][0]}/{stats_core["discount_rates_pct6"][1]}/{stats_core["discount_rates_pct6"][2]}/{stats_core["discount_rates_pct6"][3]}/{stats_core["discount_rates_pct6"][4]}。
- 行级：{PASS_LINES}+{FAIL_LINES}={len(LINE_CALC)}；MOQ不足{MOQ_FAIL}、毛利不足{MARGIN_FAIL}、双不达标{BOTH_FAIL}。
- 币种：USD {FOREIGN["USD"]:.2f}→{CNY_BY_CUR["USD"]:.2f}；EUR {FOREIGN["EUR"]:.2f}→{CNY_BY_CUR["EUR"]:.2f}；批次{BATCH_CNY:.2f}。
- 信用：敞口合计{stats_core["credit_exposure_totals"]}；所需预付{stats_core["required_prepay_pct6"]}。
- SLA：{[c["sla"] for c in QCALC]}天；截止{[c["due"].isoformat() for c in QCALC]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_报价审批任务书与规则.xlsx、附件02_客户报价单主数据.xlsx、附件03_SKU报价明细台账.xlsx、附件04_SKU主数据与毛利底线.xlsx、附件05_客户信用台账.xlsx
- deliverables/：大客户报价审批核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":date.today().isoformat(),"base_date":BASE_DATE.isoformat(),
 "fx_rates":{"USD":float(FX["USD"]),"EUR":float(FX["EUR"])},"discount_cap":float(DISC_CAP),"prepay_cap":float(PREPAY_CAP),
 "credit_review_days":CREDIT_REVIEW_DAYS,"amount_signoff":float(AMOUNT_SIGNOFF),"margin_fail_ratio":float(MARGIN_FAIL_RATIO),
 "quote_summary":{c["q"]["qid"]:dict(cust_id=c["cust"]["cust_id"],cust_name=c["cust"]["cust_name"],currency=c["q"]["currency"],credit_days=c["q"]["credit_days"],prepay=str(c["q"]["prepay"]),foreign_total=str(c["foreign"]),list_total=str(c["list_total"]),cny_total=str(c["cny"]),discount_rate=str(c["disc_rate"]),g1=c["g1"],g2=c["g2"],g3=c["g3"],conclusion=c["conclusion"],path=c["path"],sla_days=c["sla"],due_date=c["due"].isoformat(),fail_count=c["fail_count"],fail_amt=str(c["fail_amt"]),margin_fail_amt=str(c["margin_fail_amt"]),required_prepay=str(c["required_prepay"]),exposure_total=str(c["exposure_total"])) for c in QCALC},
 "line_summary":[dict(lid=l["lid"],qid=l["qid"],sku=l["sku"],qty=l["qty"],price=str(l["price"]),moq_ok=l["moq_ok"],margin_ok=l["margin_ok"],passed=l["passed"],fail_type=l["fail_type"]) for l in LINE_CALC],
 "closure_differences":CLOSURE_DIFFS,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"batch_cny_total":stats["batch_cny_total"],"line_fail_total":FAIL_LINES},ensure_ascii=False))
