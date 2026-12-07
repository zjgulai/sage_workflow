#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037498101649188 新建直营店批量开业审批核验。"""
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

TID = "7709037498101649188"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 12, 15)
OPEN_DEADLINE = date(2027, 6, 30)
REV_MIN = Decimal("800.00")
PAYBACK_MAX = Decimal("3.0")
PAYBACK_REJECT = Decimal("4.0")
RENT_RATIO_MAX = Decimal("0.10")
POP_MIN = Decimal("15.0")
MATERIAL_TOTAL = 10
LICENSE_TOTAL = 6
MILESTONE_TOTAL = 8
GRADES_PASS = {"A级", "B+级", "B级"}
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 点位主数据：id, 店名(拟), 城市, 区县, 商场, 商圈级别, 面积㎡, 3km辐射人口(万), 目标开业日, 责任大区
SITE_ROWS = [
 ("D-01","杭州滨江星光天地店","杭州","滨江区","星光天地","A级",320,32.6,"2027-04-15","华东"),
 ("D-02","南京建邺金陵中环店","南京","建邺区","金陵中环","B+级",260,21.8,"2027-05-20","华东"),
 ("D-03","广州天河太古汇店","广州","天河区","太古汇","A级",280,26.5,"2027-07-31","华南"),
 ("D-04","深圳南山海岸城店","深圳","南山区","海岸城","C级",240,12.4,"2027-05-31","华南"),
]
# 投资预算与经营测算：id, 装修, 设备, 首批商品, 开办费, 招聘培训, 开业推广,
#   月租金, 月人工, 月能耗物业, 月市场推广, 月其他, 首年营业额(万), 毛利率
BUDGET_ROWS = [
 ("D-01",200.00,52.00,72.00,18.00,16.00,32.00, 9.80,14.50,3.20,3.20,1.60, 1400.00,0.42),
 ("D-02",150.00,40.00,52.00,13.00,12.00,22.00, 7.20,14.50,3.10,2.60,1.20, 1150.00,0.40),
 ("D-03",300.00,65.00,95.00,25.00,22.00,40.00,11.50,18.00,4.00,5.00,2.20, 1750.00,0.41),
 ("D-04",140.00,36.00,48.00,12.00,11.00,20.00, 6.80,10.50,2.40,2.00,0.90,  780.00,0.38),
]
CAPEX_NAMES = ["装修工程费","设备购置费","首批商品采购","开办费用","招聘培训费","开业推广费"]
COST_NAMES = ["月租金","月人工成本","月能耗物业费","月市场推广费","月其他费用"]

LICENSE_DEFS = [
 ("营业执照（新办）","法务合规部"),("食品经营许可证","法务合规部"),("消防验收备案","工程部"),
 ("人防工程审批","工程部"),("环境保护备案","行政部"),("特种设备使用登记","设备部"),
]
LICENSE_STATUS = {
 "D-01":[("已办结","2026-11-20",""),("已办结","2026-12-02",""),("办理中","2027-01-15",""),
        ("办理中","2027-01-28",""),("已办结","2026-12-10",""),("未启动","2027-02-20","设备进场安装后办理")],
 "D-02":[("已办结","2026-12-05",""),("办理中","2027-01-10",""),("办理中","2027-01-20",""),
        ("已办结","2026-12-18",""),("办理中","2027-01-15",""),("未启动","2027-03-01","设备进场安装后办理")],
 "D-03":[("已办结","2026-12-08",""),("办理中","2027-01-12",""),
        ("受阻","2027-02-28","验收资料不齐需补充，存在顺延风险"),("办理中","2027-02-10",""),
        ("已办结","2026-12-15",""),("未启动","2027-03-15","设备进场安装后办理")],
 "D-04":[("已办结","2026-12-01",""),("已办结","2026-12-12",""),("办理中","2027-01-18",""),
        ("办理中","2027-02-05",""),("已办结","2026-12-20",""),("办理中","2027-02-25","")],
}
MILESTONE_DEFS = [
 ("M1","点位确认与租赁合同签约","门店开发专员"),("M2","装修方案设计与报审","工程部"),
 ("M3","装修施工与验收","工程部"),("M4","设备采购与安装调试","设备部"),
 ("M5","证照办理完成","法务合规部"),("M6","人员招聘与岗前培训","人力资源部"),
 ("M7","陈列物料与系统上线","运营部"),("M8","软开业与正式开业","门店筹备组"),
]
MILESTONE_STATUS = {
 "D-01":[("2026-12-20","已完成","合同已签署，诚意金已付"),("2027-01-10","进行中","方案已报审，待物业与商管确认"),
        ("2027-02-15","未开始",""),("2027-03-05","未开始",""),("2027-03-20","未开始",""),
        ("2027-03-28","未开始",""),("2027-04-08","未开始",""),("2027-04-15","未开始","软开业2027-04-08，正式开业")],
 "D-02":[("2027-01-05","已完成","合同已签署"),("2027-01-20","进行中","方案深化设计中"),
        ("2027-02-25","未开始",""),("2027-03-20","未开始",""),("2027-04-05","未开始",""),
        ("2027-04-15","未开始",""),("2027-05-05","未开始",""),("2027-05-20","未开始","正式开业")],
 "D-03":[("2027-01-15","已完成","合同已签署"),("2027-02-01","进行中","方案报审中"),
        ("2027-03-10","未开始",""),("2027-04-01","未开始",""),
        ("2027-04-30","延误","消防验收备案受阻，顺延至2027-07-10"),
        ("2027-07-15","未开始",""),("2027-07-22","未开始",""),("2027-07-31","未开始","正式开业，超出批次窗口")],
 "D-04":[("2027-01-08","已完成","合同已签署"),("2027-01-22","进行中","方案报审中"),
        ("2027-02-28","未开始",""),("2027-03-22","未开始",""),("2027-04-10","未开始",""),
        ("2027-04-20","未开始",""),("2027-05-10","未开始",""),("2027-05-31","未开始","正式开业")],
}
MATERIAL_DEFS = [
 ("门店选址评估报告","门店开发专员"),("投资预算测算表","门店开发专员"),
 ("商圈与竞品调研报告","区域运营经理"),("租赁合同或意向书","区域运营经理"),
 ("物业与消防情况说明","门店筹备经理"),("证照办理清单与进度表","门店筹备经理"),
 ("里程碑排期计划","零售运营专员"),("人员配置与培训计划","零售运营专员"),
 ("开业市场推广方案","零售运营专员"),("风险评估与应急预案","门店筹备经理"),
]
MATERIAL_STATUS = {
 "D-01":[("已提交","")]*10,
 "D-02":[("已提交","")]*8+[("部分提交","推广方案缺投放排期"),("缺失","")],
 "D-03":[("已提交","")]*9+[("部分提交","应急预案缺责任人签章")],
 "D-04":[("已提交","")]*7+[("部分提交","培训计划缺课程表"),("部分提交","推广方案缺预算明细"),("缺失","")],
}
CRITERIA = [
 ("K1","商圈级别达标","商圈级别为A级、B+级或B级"),
 ("K2","首年营业额达标","首年营业额≥800.00万元"),
 ("K3","投资回收期达标","投资回收期≤3.00年"),
 ("K4","年租金占比达标","年租金占比≤10.000000%"),
 ("K5","辐射人口达标","3km辐射人口≥15.0万人"),
 ("K6","证照无受阻","受阻证照数=0"),
 ("K7","里程碑可排","延误里程碑数=0且目标开业日≤2027-06-30"),
 ("K8","材料齐套","审批材料已提交数=10/10"),
]
ACTION = {
 "通过":"门槛指标全过且材料齐套，按层级提交开业审批；批复后进入筹备执行",
 "有条件通过":"门槛指标通过但材料不齐套，补齐缺失与部分提交项后按层级提交",
 "暂缓":"存在证照受阻或里程碑超窗等未通过项，补正后复审，本批次不提交",
 "不予通过":"商圈/营收/回收期/租金/人口等硬指标未达标，否决本次申报并归档反馈",
}
OWNER = {"通过":"门店筹备经理","有条件通过":"门店开发专员","暂缓":"区域运营经理","不予通过":"零售运营专员"}
SLA = {"通过":5,"有条件通过":10,"暂缓":15,"不予通过":5}
RESULT_ORDER = ["通过","有条件通过","暂缓","不予通过"]
LEVEL_NAME = {"L1":"L1区域总经理","L2":"L2分管副总裁","L3":"L3总经理办公会"}

STORE = {r[0]:dict(id=r[0],name=r[1],city=r[2],district=r[3],mall=r[4],grade=r[5],
                   area=r[6],pop=r[7],open=dt(r[8]),region=r[9]) for r in SITE_ROWS}
BUDGET = {r[0]:dict(capex=[D(x) for x in r[1:7]],cost=[D(x) for x in r[7:12]],
                    revenue=D(r[12]),margin=D(r[13])) for r in BUDGET_ROWS}
ORDER = [r[0] for r in SITE_ROWS]

def level_of(capex):
    if capex > Decimal("500"): return "L3"
    if capex > Decimal("300"): return "L2"
    return "L1"

def recommend(k, payback):
    if (not k["K1"]) or (not k["K2"]) or payback > PAYBACK_REJECT: return "不予通过"
    if not all(k[x] for x in ("K3","K4","K5","K6","K7")): return "暂缓"
    if not k["K8"]: return "有条件通过"
    return "通过"

STORES = {}
for sid in ORDER:
    s, b = STORE[sid], BUDGET[sid]
    capex = money(sum(b["capex"]))
    monthly = [money(x) for x in b["cost"]]
    monthly_total = money(sum(monthly))
    annual_opex = money(monthly_total * 12)
    revenue, margin = b["revenue"], b["margin"]
    gross = money(revenue * margin)
    net = money(gross - annual_opex)
    assert net > 0, sid
    payback_raw = capex / net
    payback = payback_raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rent_ratio = D(b["cost"][0]) * 12 / revenue
    run_eff = (revenue / 12 / D(s["area"])).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    lic = LICENSE_STATUS[sid]
    blocked = sum(1 for st,_,_ in lic if st == "受阻")
    done_lic = sum(1 for st,_,_ in lic if st == "已办结")
    mil = MILESTONE_STATUS[sid]
    delayed = sum(1 for _,st,_ in mil if st == "延误")
    mat = MATERIAL_STATUS[sid]
    submitted = sum(1 for st,_ in mat if st == "已提交")
    partial = sum(1 for st,_ in mat if st == "部分提交")
    missing = sum(1 for st,_ in mat if st == "缺失")
    k = {
        "K1": s["grade"] in GRADES_PASS,
        "K2": revenue >= REV_MIN,
        "K3": payback <= PAYBACK_MAX,
        "K4": rent_ratio <= RENT_RATIO_MAX,
        "K5": D(s["pop"]) >= POP_MIN,
        "K6": blocked == 0,
        "K7": delayed == 0 and s["open"] <= OPEN_DEADLINE,
        "K8": submitted == MATERIAL_TOTAL,
    }
    pass_count = sum(1 for v in k.values() if v)
    failed = [cid for cid,_,_ in CRITERIA if not k[cid]]
    rec = recommend(k, payback)
    STORES[sid] = dict(site=s, budget=b, capex=capex, monthly=monthly, monthly_total=monthly_total,
        annual_opex=annual_opex, revenue=revenue, margin=margin, gross=gross, net=net,
        payback_raw=payback_raw, payback=payback, rent_ratio=rent_ratio, run_eff=run_eff,
        licenses=lic, blocked=blocked, done_lic=done_lic, milestones=mil, delayed=delayed,
        materials=mat, submitted=submitted, partial=partial, missing=missing,
        criteria=k, pass_count=pass_count, failed=failed, k1_k7_all=all(k[x] for x in ("K1","K2","K3","K4","K5","K6","K7")),
        result=rec, level=level_of(capex), owner=OWNER[rec], sla=SLA[rec], action=ACTION[rec],
        due=BASE_DATE + timedelta(days=SLA[rec]))

MVALUES = [STORES[sid] for sid in ORDER]
CNT = Counter(m["result"] for m in MVALUES)
CRIT_PASS = {cid: sum(1 for m in MVALUES if m["criteria"][cid]) for cid,_,_ in CRITERIA}
CRIT_FAIL = {cid: len(MVALUES) - CRIT_PASS[cid] for cid,_,_ in CRITERIA}
TOTAL_CRIT = len(MVALUES) * len(CRITERIA)
TOTAL_PASS = sum(m["pass_count"] for m in MVALUES)
TOTAL_FAIL = TOTAL_CRIT - TOTAL_PASS
PASS_COUNT_DIST = Counter(m["pass_count"] for m in MVALUES)
LEVEL_CNT = Counter(m["level"] for m in MVALUES)
assert len(MVALUES) == 4 and TOTAL_CRIT == 32
assert {s: CNT[s] for s in RESULT_ORDER} == {"通过":1,"有条件通过":1,"暂缓":1,"不予通过":1}
assert CRIT_PASS == {"K1":3,"K2":3,"K3":3,"K4":3,"K5":3,"K6":3,"K7":3,"K8":1}
assert TOTAL_PASS == 22 and TOTAL_FAIL == 10
assert PASS_COUNT_DIST == Counter({8:1,7:1,5:1,2:1})
assert LEVEL_CNT == Counter({"L1":2,"L2":1,"L3":1})
CAPEX_TOTAL = money(sum(m["capex"] for m in MVALUES))
OPEX_TOTAL = money(sum(m["annual_opex"] for m in MVALUES))
GROSS_TOTAL = money(sum(m["gross"] for m in MVALUES))
NET_TOTAL = money(sum(m["net"] for m in MVALUES))
MONTHLY_TOTAL = money(sum(m["monthly_total"] for m in MVALUES))
assert money(GROSS_TOTAL - OPEX_TOTAL) == NET_TOTAL
assert CAPEX_TOTAL == Decimal("1493.00") and NET_TOTAL == Decimal("571.50")
LIC_ALL = [x for m in MVALUES for x in m["licenses"]]
MIL_ALL = [x for m in MVALUES for x in m["milestones"]]
MAT_ALL = [x for m in MVALUES for x in m["materials"]]
LIC_STAT = Counter(st for st,_,_ in LIC_ALL)
MIL_STAT = Counter(st for _,st,_ in MIL_ALL)
MAT_STAT = Counter(st for st,_ in MAT_ALL)
assert (len(LIC_ALL), len(MIL_ALL), len(MAT_ALL)) == (24, 32, 40)
assert LIC_STAT == Counter({"已办结":10,"办理中":10,"未启动":3,"受阻":1})
assert MIL_STAT == Counter({"已完成":4,"进行中":4,"未开始":23,"延误":1})
assert MAT_STAT == Counter({"已提交":34,"部分提交":4,"缺失":2})
assert sum(m["blocked"] for m in MVALUES) == 1 and sum(m["delayed"] for m in MVALUES) == 1
assert (sum(m["submitted"] for m in MVALUES), sum(m["partial"] for m in MVALUES), sum(m["missing"] for m in MVALUES)) == (34,4,2)
PAYBACKS = {sid: STORES[sid]["payback"] for sid in ORDER}
assert PAYBACKS == {"D-01":Decimal("1.95"),"D-02":Decimal("2.47"),"D-03":Decimal("2.39"),"D-04":Decimal("10.60")}
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, NUM4 = '0.00', '0.000000%', '#,##0', '0.0000'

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
# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批任务书",f"{ENTITY} · 新建直营店开业审批任务书",["项目","内容"],[
 ["批次","2026年四季度新建直营店开业审批批次（华东/华南候选点位）"],
 ["审批基准日","2026-12-15"],["开业窗口","目标开业日不晚于2027-06-30"],
 ["候选对象","4家新建直营店候选点位；每家完成选址评估、投资预算测算、证照办理、里程碑排期、门槛指标核对、材料齐套检查与审批建议判定"],
 ["输出","门店开业审批核验报告.xlsx"],
 ["判定口径","门槛指标逐项核对→材料齐套检查→审批建议与层级判定；规则以附件01为准"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"门槛指标规则",f"{ENTITY} · 开业审批门槛指标K1~K8",["指标","名称","判定口径","数据来源"],
 [[cid,name,desc,"附件02~05"] for cid,name,desc in CRITERIA],[10,18,72,14])
sheet_table(wb,"审批层级与建议规则",f"{ENTITY} · 审批层级与建议判定规则",["规则","口径","优先级"],[
 ["不予通过","K1商圈未达标、K2营业额未达标或投资回收期>4.0年，任一命中即否决","1"],
 ["暂缓","K3~K7任一未通过（回收期3~4年、租金占比超、人口不足、证照受阻、里程碑超窗），补正后复审","2"],
 ["有条件通过","K1~K7全部通过但K8材料不齐套，补齐后按层级提交","3"],
 ["通过","K1~K8全部通过，按层级提交开业审批","4"],
 ["审批层级","投资总额≤300万→L1区域总经理；>300万且≤500万→L2分管副总裁；>500万→L3总经理办公会","按金额"],
 ["SLA","通过5天/有条件10天/暂缓15天/不予5天","执行"]],[30,84,14])
sheet_table(wb,"应办应交清单",f"{ENTITY} · 证照、里程碑与材料应办应交清单",["类别","名称","数量"],
 [["证照",n,1] for n,_d in LICENSE_DEFS]
 +[["里程碑",f"{code} {name}",1] for code,name,_o in MILESTONE_DEFS]
 +[["材料",n,1] for n,_o in MATERIAL_DEFS],[14,40,8])
wb.save(os.path.join(ATT,"附件01_开业审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"点位清单",f"{ENTITY} · 4家新建直营店候选点位清单",
 ["点位ID","门店名称（拟）","城市","区县","商场/项目","商圈级别","门店面积（㎡）","3km辐射人口（万）","月租金（万元）","目标开业日","责任大区"],
 [[sid,m["site"]["name"],m["site"]["city"],m["site"]["district"],m["site"]["mall"],m["site"]["grade"],m["site"]["area"],m["site"]["pop"],
   float(STORES[sid]["budget"]["cost"][0]),m["site"]["open"],m["site"]["region"]] for sid,m in zip(ORDER,MVALUES)],
 [10,24,10,10,14,10,14,16,14,14,10],{7:INT,8:"0.0",9:NUM2,10:"yyyy-mm-dd"},
 ["月租金为月度租金（万元）；目标开业日为申报计划，批次窗口截止2027-06-30。"])
sheet_table(wb,"选址评估口径",f"{ENTITY} · 选址评估字段口径",["字段","口径"],[
 ["商圈级别"," mall所在商圈评级：A级核心商圈、B+级次核心、B级一般商圈、C级弱势商圈；门槛要求A级/B+级/B级"],
 ["门店面积","按商场租赁合同可租面积（㎡），不含公摊"],
 ["3km辐射人口","门店周边3公里常住人口（万人），按商圈人流监测平台口径"],
 ["月租金","月度租金（万元，不含物业与推广费用）；年租金=月租金×12"],
 ["目标开业日","申报计划开业日；批次开业窗口截止2027-06-30，超窗按里程碑未达标处理"]],[16,96])
wb.save(os.path.join(ATT,"附件02_候选点位与选址评估.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预算测算底稿",f"{ENTITY} · 投资预算与经营测算底稿（4家候选点位）",
 ["点位ID","门店名称（拟）","装修工程费","设备购置费","首批商品采购","开办费用","招聘培训费","开业推广费","月租金","月人工成本","月能耗物业费","月市场推广费","月其他费用","首年营业额（万元）","毛利率","门店面积（㎡）"],
 [[sid,m["site"]["name"]]+[float(x) for x in m["budget"]["capex"]]+[float(x) for x in m["budget"]["cost"]]
  +[float(m["revenue"]),float(m["margin"]),m["site"]["area"]] for sid,m in zip(ORDER,MVALUES)],
 [10,24]+[12]*6+[12]*5+[14,10,10,10],
 {3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:PCT6,16:INT},
 ["金额单位均为万元；毛利率为小数（0.42=42%）；本表只提供测算输入，不含合计、回收期与占比等派生结果。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 预算测算口径",["项目","口径"],[
 ["投资总额","装修+设备+首批商品+开办费+招聘培训+开业推广六项合计（万元）"],
 ["月运营成本","月租金+月人工+月能耗物业+月市场推广+月其他五项合计（万元/月）"],
 ["年运营费用","月运营成本合计×12（万元/年）"],
 ["年毛利额","首年营业额×毛利率（万元/年）"],
 ["年净现金流","年毛利额-年运营费用（万元/年）；回收期=投资总额/年净现金流（年）"],
 ["年租金占比","月租金×12/首年营业额；门槛≤10.000000%"],
 ["月坪效","首年营业额/12/门店面积（万元/㎡/月）"],
 ["舍入","金额Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数"]],[16,96])
wb.save(os.path.join(ATT,"附件03_投资预算与经营测算底稿.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
lic_rows=[]
for sid,m in zip(ORDER,MVALUES):
    for i,((lname,dept),(st,plan,remark)) in enumerate(zip(LICENSE_DEFS,m["licenses"])):
        lic_rows.append([sid,m["site"]["name"],lname,st,dept,dt(plan),remark])
sheet_table(wb,"证照办理台账",f"{ENTITY} · 6项证照办理台账（4家×6=24行）",
 ["点位ID","门店名称","证照名称","办理状态","责任部门","计划办结日","备注"],lic_rows,
 [10,24,20,10,12,14,44],{6:"yyyy-mm-dd"},
 ["办理状态：已办结/办理中/未启动/受阻；受阻=验收或审批被卡住，须补正后复审。"])
mil_rows=[]
for sid,m in zip(ORDER,MVALUES):
    for (code,mname,owner),(plan,st,remark) in zip(MILESTONE_DEFS,m["milestones"]):
        mil_rows.append([sid,m["site"]["name"],f"{code} {mname}",dt(plan),st,owner,remark])
sheet_table(wb,"里程碑排期",f"{ENTITY} · 8节点里程碑排期（4家×8=32行）",
 ["点位ID","门店名称","里程碑","计划完成日","状态","责任岗位","备注"],mil_rows,
 [10,24,26,14,10,14,44],{4:"yyyy-mm-dd"},
 ["状态：已完成/进行中/未开始/延误；延误=已发生计划外顺延，须重新评估开业窗口。"])
sheet_table(wb,"状态口径",f"{ENTITY} · 证照与里程碑状态口径",["状态","适用","判定影响"],[
 ["已办结/已完成","手续或节点已完成并有凭证","计入完成"],
 ["办理中/进行中","已提交或施工中，未完成","计入在途，不判受阻/延误"],
 ["未启动/未开始","尚未提交或未开工","计入待办，不判受阻/延误"],
 ["受阻","被主管部门或验收卡住，需补正","K6未通过"],
 ["延误","已发生计划外顺延或开业日超窗","K7未通过"]],[12,40,30])
wb.save(os.path.join(ATT,"附件04_证照与里程碑台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
mat_rows=[]
for sid,m in zip(ORDER,MVALUES):
    for i,((mname,owner),(st,remark)) in enumerate(zip(MATERIAL_DEFS,m["materials"])):
        mat_rows.append([sid,m["site"]["name"],i+1,mname,st,owner,remark])
sheet_table(wb,"材料提交台账",f"{ENTITY} · 审批材料提交台账（4家×10=40行）",
 ["点位ID","门店名称","序号","审批材料名称","提交状态","责任岗位","备注"],mat_rows,
 [10,24,8,26,10,14,36],None,
 ["提交状态：已提交/部分提交/缺失；齐套=10项全部已提交，部分提交与缺失均计未齐套。"])
sheet_table(wb,"材料清单与齐套口径",f"{ENTITY} · 审批材料清单与齐套口径",["项目","口径"],[
 ["应交材料","门店选址评估报告、投资预算测算表、商圈与竞品调研报告、租赁合同或意向书、物业与消防情况说明、证照办理清单与进度表、里程碑排期计划、人员配置与培训计划、开业市场推广方案、风险评估与应急预案（共10项）"],
 ["已提交","材料已上传且完整可审","计入齐套"],
 ["部分提交","材料存在但缺章节、缺签章或缺附件","计未齐套"],
 ["缺失","未提交","计未齐套"],
 ["齐套判定","已提交数=10为齐套；否则不齐套，须补齐后按层级提交"]],[16,96])
wb.save(os.path.join(ATT,"附件05_审批材料清单与缺口.xlsx"))
# ---------- deliverable ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
SNAP="'源数据快照'!$A$4:$K$7"; BUDGET_R="'投资预算测算'!$A$4:$X$7"
GATE_R="'门槛指标核对'!$A$4:$U$7"
LIC_A="'证照办理台账'!$A$4:$A$27"; LIC_G="'证照办理台账'!$G$4:$G$27"
MIL_A="'里程碑排期'!$A$4:$A$35"; MIL_G="'里程碑排期'!$G$4:$G$35"
MAT_A="'材料齐套核对'!$A$4:$A$43"; MAT_E="'材料齐套核对'!$E$4:$E$43"
GATE_S="'门槛指标核对'!"
OV="'审批结论总览'"

# Sheet 1: 审批结论总览
ws=wb.create_sheet("审批结论总览")
ws.cell(1,1,f"{ENTITY} · 新建直营店批量开业审批核验报告").font=TF; ws.merge_cells("A1:C1")
for row,label,val,fmt in [
 (3,"审批基准日",BASE_DATE,"yyyy-mm-dd"),(4,"开业窗口截止日",OPEN_DEADLINE,"yyyy-mm-dd"),
 (5,"K1商圈级别口径","A级/B+级/B级",None),(6,"K2首年营业额下限（万元）",800.0,NUM2),
 (7,"K3投资回收期上限（年）",3.0,NUM2),(8,"K4年租金占比上限",0.1,PCT6),
 (9,"K5辐射人口下限（万）",15.0,NUM2),(10,"K6受阻证照上限",0,INT),
 (11,"K7里程碑延误上限",0,INT),(12,"K8材料齐套要求","10项全部已提交",None),
 (13,"应交材料数（项）",10,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,15,j,h,bold=True,fill=HDR)
overview=[
 ["候选点位数",("=COUNTA('审批建议与层级'!$A$4:$A$7)",4),"华东2家+华南2家新建直营店",INT],
 ["门槛判定项",("=B16*8",32),"4家×8项门槛指标",INT],
 ["门槛通过项",("=SUM('门槛指标核对'!$S$4:$S$7)",22),"逐项判定合计",INT],
 ["门槛未通过项",("=B17-B18",10),"32-22",INT],
 ["全部门槛通过店数",("=COUNTIF('门槛指标核对'!$S$4:$S$7,8)",1),"K1~K8全过",INT],
 ["审批建议-通过",("=COUNTIF('审批建议与层级'!$E$4:$E$7,\"通过\")",1),"K1~K8全过",INT],
 ["审批建议-有条件通过",("=COUNTIF('审批建议与层级'!$E$4:$E$7,\"有条件通过\")",1),"仅材料不齐",INT],
 ["审批建议-暂缓",("=COUNTIF('审批建议与层级'!$E$4:$E$7,\"暂缓\")",1),"证照/里程碑未过",INT],
 ["审批建议-不予通过",("=COUNTIF('审批建议与层级'!$E$4:$E$7,\"不予通过\")",1),"硬指标未达标",INT],
 ["建议合计",("=SUM(B21:B24)",4),"四类互斥",INT],
 ["L1区域总经理层级",("=COUNTIF('审批建议与层级'!$D$4:$D$7,\"L1区域总经理\")",2),"投资≤300万",INT],
 ["L2分管副总裁层级",("=COUNTIF('审批建议与层级'!$D$4:$D$7,\"L2分管副总裁\")",1),"300<投资≤500万",INT],
 ["L3总经理办公会层级",("=COUNTIF('审批建议与层级'!$D$4:$D$7,\"L3总经理办公会\")",1),"投资>500万",INT],
 ["层级合计",("=SUM(B26:B28)",4),"三层互斥",INT],
 ["批准投资总额（万元）",("=SUM('投资预算测算'!$I$4:$I$7)",float(CAPEX_TOTAL)),"六项成本合计",NUM2],
 ["年净现金流合计（万元）",("=SUM('投资预算测算'!$T$4:$T$7)",float(NET_TOTAL)),"毛利-运营费用",NUM2],
 ["勾稽校验未通过数",("=COUNTIF('勾稽复算'!$E$4:$E$22,\"失败\")",0),"全部勾稽差=0",INT],
]
for i,row in enumerate(overview,16):
    put(ws,i,1,row[0]); put(ws,i,2,row[1],fmt=row[3]); put(ws,i,3,row[2])
autowidth(ws,[30,14,52]); wrap_all(ws,1)

# Sheet 2: 投资预算测算
ws=wb.create_sheet("投资预算测算")
bh=["点位ID","门店名称","装修工程费","设备购置费","首批商品采购","开办费用","招聘培训费","开业推广费","投资总额（万元）","月租金","月人工成本","月能耗物业费","月市场推广费","月其他费用","月运营成本合计","年运营费用（万元）","首年营业额（万元）","毛利率","年毛利额（万元）","年净现金流（万元）","投资回收期（年）","年租金占比","门店面积（㎡）","月坪效（万元/㎡/月）"]
ws.cell(1,1,f"{ENTITY} · 投资预算测算与回收测算（4家）").font=TF; ws.merge_cells("A1:X1")
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
for i,m in enumerate(MVALUES):
    r=i+4; b=m["budget"]
    vals=[m["site"]["id"],m["site"]["name"]]+[float(x) for x in b["capex"]]
    vals+=[("=ROUND(SUM(C%d:H%d),2)"%(r,r),float(m["capex"]))]
    vals+=[float(x) for x in b["cost"]]
    vals+=[("=ROUND(J%d+K%d+L%d+M%d+N%d,2)"%(r,r,r,r,r),float(m["monthly_total"])),
           ("=ROUND(O%d*12,2)"%r,float(m["annual_opex"])),
           float(m["revenue"]),float(m["margin"]),
           ("=ROUND(Q%d*R%d,2)"%(r,r),float(m["gross"])),
           ("=ROUND(S%d-P%d,2)"%(r,r),float(m["net"])),
           ("=ROUND(I%d/T%d,2)"%(r,r),float(m["payback"])),
           ("=J%d*12/Q%d"%(r,r),float(m["rent_ratio"])),
           ("=IFERROR(VLOOKUP(A%d,%s,7,FALSE),0)"%(r,SNAP),m["site"]["area"]),
           ("=ROUND(Q%d/12/W%d,4)"%(r,r),float(m["run_eff"]))]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:PCT6,19:NUM2,20:NUM2,21:NUM2,22:PCT6,23:INT,24:NUM4}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,9,1,"合计",bold=True)
for col,exp in [("C",sum(float(m["budget"]["capex"][0]) for m in MVALUES)),("D",sum(float(m["budget"]["capex"][1]) for m in MVALUES)),("E",sum(float(m["budget"]["capex"][2]) for m in MVALUES)),("F",sum(float(m["budget"]["capex"][3]) for m in MVALUES)),("G",sum(float(m["budget"]["capex"][4]) for m in MVALUES)),("H",sum(float(m["budget"]["capex"][5]) for m in MVALUES)),("I",float(CAPEX_TOTAL)),("J",sum(float(m["budget"]["cost"][0]) for m in MVALUES)),("K",sum(float(m["budget"]["cost"][1]) for m in MVALUES)),("L",sum(float(m["budget"]["cost"][2]) for m in MVALUES)),("M",sum(float(m["budget"]["cost"][3]) for m in MVALUES)),("N",sum(float(m["budget"]["cost"][4]) for m in MVALUES)),("O",float(MONTHLY_TOTAL)),("P",float(OPEX_TOTAL)),("Q",float(sum(m["revenue"] for m in MVALUES))),("S",float(GROSS_TOTAL)),("T",float(NET_TOTAL))]:
    put(ws,9,ord(col)-64,("=SUM(%s4:%s7)"%(col,col),exp),fmt=NUM2,bold=True)
autowidth(ws,[10,24,12,12,14,12,14,14,14,10,12,14,14,10,14,16,16,10,16,16,12,12,12,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 3: 证照办理台账
ws=wb.create_sheet("证照办理台账")
ws.cell(1,1,f"{ENTITY} · 证照办理台账（4家×6=24行）").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["点位ID","门店名称","证照名称","办理状态","责任部门","计划办结日","受阻标记","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
r=4
for m in MVALUES:
    for i,((lname,dept),(st,plan,remark)) in enumerate(zip(LICENSE_DEFS,m["licenses"])):
        vals=[m["site"]["id"],m["site"]["name"],lname,st,dept,dt(plan),("=IF(D%d=\"受阻\",1,0)"%r,1 if st=="受阻" else 0),remark]
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==6 else INT if j==7 else None)
        r+=1
put(ws,30,1,"办理状态分布",bold=True); ws.merge_cells("A30:H30")
for j,h in enumerate(["办理状态","数量"],1): put(ws,31,j,h,bold=True,fill=HDR)
for i,st in enumerate(["已办结","办理中","未启动","受阻"],32):
    put(ws,i,1,st); put(ws,i,2,(f'=COUNTIF($D$4:$D$27,A{i})',LIC_STAT[st]),fmt=INT)
autowidth(ws,[10,24,20,10,12,14,10,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 4: 里程碑排期
ws=wb.create_sheet("里程碑排期")
ws.cell(1,1,f"{ENTITY} · 里程碑排期（4家×8=32行）").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["点位ID","门店名称","里程碑","计划完成日","状态","责任岗位","延误标记","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
r=4
for m in MVALUES:
    for (code,mname,owner),(plan,st,remark) in zip(MILESTONE_DEFS,m["milestones"]):
        vals=[m["site"]["id"],m["site"]["name"],f"{code} {mname}",dt(plan),st,owner,("=IF(E%d=\"延误\",1,0)"%r,1 if st=="延误" else 0),remark]
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==4 else INT if j==7 else None)
        r+=1
put(ws,38,1,"里程碑状态分布",bold=True); ws.merge_cells("A38:H38")
for j,h in enumerate(["状态","数量"],1): put(ws,39,j,h,bold=True,fill=HDR)
for i,st in enumerate(["已完成","进行中","未开始","延误"],40):
    put(ws,i,1,st); put(ws,i,2,(f'=COUNTIF($E$4:$E$35,A{i})',MIL_STAT[st]),fmt=INT)
autowidth(ws,[10,24,28,14,10,14,10,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 5: 材料齐套核对
ws=wb.create_sheet("材料齐套核对")
ws.cell(1,1,f"{ENTITY} · 审批材料提交台账（4家×10=40行）").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["点位ID","门店名称","序号","审批材料名称","提交状态","责任岗位","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
r=4
for m in MVALUES:
    for i,((mname,owner),(st,remark)) in enumerate(zip(MATERIAL_DEFS,m["materials"])):
        vals=[m["site"]["id"],m["site"]["name"],i+1,mname,st,owner,remark]
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==3 else None)
        r+=1
put(ws,45,1,"分店齐套汇总",bold=True); ws.merge_cells("A45:G45")
for j,h in enumerate(["点位ID","已提交数","部分提交数","缺失数","齐套率","齐套判定"],1): put(ws,46,j,h,bold=True,fill=HDR)
for i,m in enumerate(MVALUES):
    r=47+i; sid=m["site"]["id"]
    vals=[sid,
      (f'=COUNTIFS($A$4:$A$43,A{r},$E$4:$E$43,"已提交")',m["submitted"]),
      (f'=COUNTIFS($A$4:$A$43,A{r},$E$4:$E$43,"部分提交")',m["partial"]),
      (f'=COUNTIFS($A$4:$A$43,A{r},$E$4:$E$43,"缺失")',m["missing"]),
      (f'=B{r}/{MATERIAL_TOTAL}',m["submitted"]/MATERIAL_TOTAL),
      (f'=IF(B{r}={MATERIAL_TOTAL},"齐套","不齐套")',"齐套" if m["submitted"]==MATERIAL_TOTAL else "不齐套")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==5 else INT if j in (2,3,4) else None)
autowidth(ws,[10,24,8,28,10,14,36]); wrap_all(ws,1); ws.freeze_panes="A4"
# Sheet 6: 门槛指标核对
ws=wb.create_sheet("门槛指标核对")
gh=["点位ID","门店名称","城市","商圈级别","门店面积（㎡）","3km辐射人口（万）","目标开业日","首年营业额（万元）","投资回收期（年）","年租金占比","K1商圈级别","K2营业额达标","K3回收期达标","K4租金占比达标","K5辐射人口达标","K6证照无受阻","K7里程碑可排","K8材料齐套","门槛通过数","K1~K7全过","未通过指标"]
ws.cell(1,1,f"{ENTITY} · 门槛指标K1~K8逐项核对（4家×8=32项）").font=TF; ws.merge_cells("A1:U1")
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
FAIL_LABEL={"K1":"K1商圈级别","K2":"K2营业额","K3":"K3回收期","K4":"K4租金占比","K5":"K5辐射人口","K6":"K6证照受阻","K7":"K7里程碑超窗","K8":"K8材料不齐"}
CRIT_IDX={cid:i+11 for i,(cid,_,_) in enumerate(CRITERIA)}
for i,m in enumerate(MVALUES):
    r=i+4; sid=m["site"]["id"]
    vals=[sid,
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),"")',m["site"]["name"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},3,FALSE),"")',m["site"]["city"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},6,FALSE),"")',m["site"]["grade"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},7,FALSE),0)',m["site"]["area"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},8,FALSE),0)',float(m["site"]["pop"])),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},9,FALSE),"")',to_excel(m["site"]["open"])),
      (f'=IFERROR(VLOOKUP($A{r},{BUDGET_R},17,FALSE),0)',float(m["revenue"])),
      (f'=IFERROR(VLOOKUP($A{r},{BUDGET_R},21,FALSE),0)',float(m["payback"])),
      (f'=IFERROR(VLOOKUP($A{r},{BUDGET_R},22,FALSE),0)',float(m["rent_ratio"])),
      (f'=IF(OR(D{r}="A级",D{r}="B+级",D{r}="B级"),"通过","未通过")',"通过" if m["criteria"]["K1"] else "未通过"),
      (f'=IF(H{r}>={OV}!$B$6,"通过","未通过")',"通过" if m["criteria"]["K2"] else "未通过"),
      (f'=IF(I{r}<={OV}!$B$7,"通过","未通过")',"通过" if m["criteria"]["K3"] else "未通过"),
      (f'=IF(J{r}<={OV}!$B$8,"通过","未通过")',"通过" if m["criteria"]["K4"] else "未通过"),
      (f'=IF(F{r}>={OV}!$B$9,"通过","未通过")',"通过" if m["criteria"]["K5"] else "未通过"),
      (f'=IF(COUNTIFS({LIC_A},$A{r},{LIC_G},1)=0,"通过","未通过")',"通过" if m["criteria"]["K6"] else "未通过"),
      (f'=IF(AND(COUNTIFS({MIL_A},$A{r},{MIL_G},1)=0,G{r}<={OV}!$B$4),"通过","未通过")',"通过" if m["criteria"]["K7"] else "未通过"),
      (f'=IF(COUNTIFS({MAT_A},$A{r},{MAT_E},"已提交")={OV}!$B$13,"通过","未通过")',"通过" if m["criteria"]["K8"] else "未通过"),
      (f'=COUNTIF(K{r}:R{r},"通过")',m["pass_count"]),
      (f'=IF(COUNTIF(K{r}:Q{r},"未通过")=0,"是","否")',"是" if m["k1_k7_all"] else "否"),
      "、".join(FAIL_LABEL[c] for c in m["failed"]) or "无"]
    fmts={5:INT,6:"0.0",7:"yyyy-mm-dd",8:NUM2,9:NUM2,10:PCT6,19:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,24,10,10,12,14,14,14,12,12,12,12,12,12,12,12,12,12,10,10,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 7: 审批建议与层级
ws=wb.create_sheet("审批建议与层级")
ah=["点位ID","门店名称","投资总额（万元）","应报审批层级","审批建议","门槛通过数","K1~K7全过","未通过指标数","主责岗位","执行动作","SLA天数","反馈/提交截止日","补正与说明"]
ws.cell(1,1,f"{ENTITY} · 审批建议与层级判定（4家）").font=TF; ws.merge_cells("A1:M1")
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
def rec_formula(r):
    return (f'=IF(OR({GATE_S}K{r}="未通过",{GATE_S}L{r}="未通过",{GATE_S}I{r}>4),"不予通过",'
     f'IF(OR({GATE_S}M{r}="未通过",{GATE_S}N{r}="未通过",{GATE_S}O{r}="未通过",{GATE_S}P{r}="未通过",{GATE_S}Q{r}="未通过"),"暂缓",'
     f'IF({GATE_S}R{r}="未通过","有条件通过","通过")))')
NOTE={
 "D-01":"K1~K8全部通过且材料齐套，报L2分管副总裁审批",
 "D-02":"K1~K7通过，材料10项中2项未齐套（部分提交1、缺失1），补齐后报L1区域总经理",
 "D-03":"证照受阻+里程碑延误+材料不齐三项未过，暂缓，本批次不提交；消防验收复审后重报L3",
 "D-04":"商圈C级且营收/回收期/租金/人口多项硬指标未达标，不予通过，归档反馈",
}
for i,m in enumerate(MVALUES):
    r=i+4; sid=m["site"]["id"]
    vals=[sid,
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),"")',m["site"]["name"]),
      (f'=IFERROR(VLOOKUP($A{r},{BUDGET_R},9,FALSE),0)',float(m["capex"])),
      (f'=IF(C{r}>500,"L3总经理办公会",IF(C{r}>300,"L2分管副总裁","L1区域总经理"))',LEVEL_NAME[m["level"]]),
      (rec_formula(r),m["result"]),
      (f'=IFERROR(VLOOKUP($A{r},{GATE_R},19,FALSE),0)',m["pass_count"]),
      (f'=IFERROR(VLOOKUP($A{r},{GATE_R},20,FALSE),"")',"是" if m["k1_k7_all"] else "否"),
      (f'=COUNTIF({GATE_S}K{r}:R{r},"未通过")',len(m["failed"])),
      (f'=IFERROR(VLOOKUP(E{r},$A$13:$D$16,2,FALSE),"")',m["owner"]),
      (f'=IFERROR(VLOOKUP(E{r},$A$13:$D$16,4,FALSE),"")',m["action"]),
      (f'=IFERROR(VLOOKUP(E{r},$A$13:$D$16,3,FALSE),0)',m["sla"]),
      (f'={OV}!$B$3+K{r}',to_excel(m["due"])),
      NOTE[sid]]
    fmts={3:NUM2,11:INT,12:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,11,1,"审批建议规则表",bold=True); ws.merge_cells("A11:D11")
for j,h in enumerate(["审批建议","主责岗位","SLA天数","执行动作"],1): put(ws,12,j,h,bold=True,fill=HDR)
for i,rec in enumerate(RESULT_ORDER,13):
    put(ws,i,1,rec); put(ws,i,2,OWNER[rec]); put(ws,i,3,SLA[rec],fmt=INT); put(ws,i,4,ACTION[rec])
put(ws,17,1,"审批层级规则",bold=True); ws.merge_cells("A17:C17")
for j,h in enumerate(["投资总额（万元）","应报层级","审批说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
for i,(cond,lvl,note) in enumerate([("≤300","L1区域总经理","区域总经理审批"),(">300且≤500","L2分管副总裁","分管副总裁审批"),(">500","L3总经理办公会","总经理办公会审批")],19):
    put(ws,i,1,cond); put(ws,i,2,lvl); put(ws,i,3,note)
autowidth(ws,[10,24,14,16,12,10,10,12,14,64,8,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"
# Sheet 8: 勾稽复算
ws=wb.create_sheet("勾稽复算")
ws.cell(1,1,f"{ENTITY} · 审批核验勾稽复算").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
crit_cols="KLMNOPQR"
checks=[
 ("点位覆盖一致性","=COUNTA('审批建议与层级'!$A$4:$A$7)",4,"=COUNTA('门槛指标核对'!$A$4:$A$7)",4,INT,"审批表与核对表点位数一致"),
 ("门槛判定项总数","=COUNTA('门槛指标核对'!$K$4:$R$7)",32,"=COUNTA('门槛指标核对'!$A$4:$A$7)*8",32,INT,"4家×8项=32项判定"),
 ("门槛通过项合计","=SUM('门槛指标核对'!$S$4:$S$7)",22,"=COUNTIF('门槛指标核对'!$K$4:$R$7,\"通过\")",22,INT,"逐项合计=判定口径"),
 ("门槛未通过项合计","=COUNTA('门槛指标核对'!$K$4:$R$7)-SUM('门槛指标核对'!$S$4:$S$7)",10,"=COUNTIF('门槛指标核对'!$K$4:$R$7,\"未通过\")",10,INT,"判定项-通过项=未通过项"),
 ("K1~K8分项通过合计","=SUM('门槛指标核对'!$S$4:$S$7)",22,"="+"+".join(f"COUNTIF('门槛指标核对'!${c}$4:${c}$7,\"通过\")" for c in crit_cols),22,INT,"八指标通过数逐列合计"),
 ("审批建议四类合计","=SUM('审批结论总览'!$B$21:$B$24)",4,"=COUNTA('审批建议与层级'!$E$4:$E$7)",4,INT,"通过+有条件+暂缓+不予=4"),
 ("审批层级合计","=SUM('审批结论总览'!$B$26:$B$28)",4,"=COUNTA('审批建议与层级'!$D$4:$D$7)",4,INT,"L1+L2+L3=4"),
 ("投资预算分项合计","=SUM('投资预算测算'!$C$4:$H$7)",float(CAPEX_TOTAL),"=SUM('投资预算测算'!$I$4:$I$7)",float(CAPEX_TOTAL),NUM2,"六项成本分项=投资总额"),
 ("月成本分项合计","=SUM('投资预算测算'!$J$4:$N$7)",float(MONTHLY_TOTAL),"=SUM('投资预算测算'!$O$4:$O$7)",float(MONTHLY_TOTAL),NUM2,"五项月成本=月成本合计"),
 ("年净现金流桥接","=SUM('投资预算测算'!$S$4:$S$7)-SUM('投资预算测算'!$P$4:$P$7)",float(NET_TOTAL),"=SUM('投资预算测算'!$T$4:$T$7)",float(NET_TOTAL),NUM2,"毛利合计-运营合计=净现金流"),
 ("年租金占比抽查D-01","='投资预算测算'!$J$4*12/'投资预算测算'!$Q$4",float(STORES["D-01"]["rent_ratio"]),"='投资预算测算'!$V$4",float(STORES["D-01"]["rent_ratio"]),PCT6,"重算占比=单元格值"),
 ("年租金占比抽查D-04","='投资预算测算'!$J$7*12/'投资预算测算'!$Q$7",float(STORES["D-04"]["rent_ratio"]),"='投资预算测算'!$V$7",float(STORES["D-04"]["rent_ratio"]),PCT6,"超阈值点位复核"),
 ("证照台账行数","=COUNTA('证照办理台账'!$A$4:$A$27)",24,"=COUNTA('审批建议与层级'!$A$4:$A$7)*6",24,INT,"4家×6证照=24行"),
 ("里程碑行数","=COUNTA('里程碑排期'!$A$4:$A$35)",32,"=COUNTA('审批建议与层级'!$A$4:$A$7)*8",32,INT,"4家×8里程碑=32行"),
 ("材料行数","=COUNTA('材料齐套核对'!$A$4:$A$43)",40,"=COUNTA('审批建议与层级'!$A$4:$A$7)*10",40,INT,"4家×10材料=40行"),
 ("受阻证照合计","=SUM('证照办理台账'!$G$4:$G$27)",1,"=1",1,INT,"D-03消防验收备案受阻"),
 ("延误里程碑合计","=SUM('里程碑排期'!$G$4:$G$35)",1,"=1",1,INT,"D-03证照办理节点延误"),
 ("缺失材料合计","=COUNTIFS('材料齐套核对'!$E$4:$E$43,\"缺失\")",2,"=2",2,INT,"D-02/D-04各1项缺失"),
 ("部分提交材料合计","=COUNTIFS('材料齐套核对'!$E$4:$E$43,\"部分提交\")",4,"=4",4,INT,"D-02×1+D-03×1+D-04×2"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[24,16,16,10,10,52]); wrap_all(ws,1)

# Sheet 9: 源数据快照
ws=wb.create_sheet("源数据快照")
ws.cell(1,1,f"{ENTITY} · 点位主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["点位ID","门店名称","城市","区县","商场/项目","商圈级别","门店面积（㎡）","3km辐射人口（万）","目标开业日","责任大区","商圈备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
ZONE_NOTE={"D-01":"滨江核心商圈","D-02":"建邺次核心商圈","D-03":"天河高端商圈","D-04":"南山社区商圈"}
for i,m in enumerate(MVALUES):
    s=m["site"]; r=i+4
    vals=[s["id"],s["name"],s["city"],s["district"],s["mall"],s["grade"],s["area"],float(s["pop"]),s["open"],s["region"],ZONE_NOTE[s["id"]]]
    fmts={7:INT,8:"0.0",9:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,24,10,10,14,10,12,16,14,10,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Save and independent readback validation.
name="门店开业审批核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["门槛指标核对"]
for idx,m in enumerate(MVALUES,4):
    kfails=sum(1 for c in range(11,19) if detail.cell(idx,c).value=="未通过")
    assert kfails == 8-m["pass_count"],(idx,kfails,m["pass_count"])
    rec=wv["审批建议与层级"].cell(idx,5).value
    assert rec == m["result"],(idx,rec,m["result"])
assert sum(wv["审批结论总览"].cell(r,2).value for r in range(21,25)) == 4
assert all(wv["勾稽复算"].cell(r,5).value == "通过" for r in range(4,23))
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
ids_text={s:"、".join(m["site"]["id"] for m in MVALUES if m["result"]==s) for s in RESULT_ORDER}
crit_ids={cid:"、".join(m["site"]["id"] for m in MVALUES if not m["criteria"][cid]) or "无" for cid,_,_ in CRITERIA}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in RESULT_ORDER}
CRIT_PCT={cid:pct6(D(CRIT_PASS[cid])/D(len(MVALUES))) for cid,_,_ in CRITERIA}
PAYBACK_TXT={sid:f"{STORES[sid]['payback']:.2f}" for sid in ORDER}
RATIO_PCT={sid:pct6(STORES[sid]["rent_ratio"]) for sid in ORDER}
EFF_TXT={sid:f"{STORES[sid]['run_eff']:.4f}" for sid in ORDER}
TODAY=date.today().isoformat()

stats_core={
 "store_total":len(MVALUES),"criterion_count":len(CRITERIA),"criterion_evaluations":TOTAL_CRIT,
 "criterion_pass_total":TOTAL_PASS,"criterion_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"level_counts":{k:LEVEL_CNT[k] for k in ("L1","L2","L3")},
 "criteria_pass_counts":CRIT_PASS,"criteria_fail_counts":CRIT_FAIL,"criteria_pass_pct6":CRIT_PCT,"criteria_fail_ids":crit_ids,
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "capex_total":float(CAPEX_TOTAL),"annual_opex_total":float(OPEX_TOTAL),"gross_profit_total":float(GROSS_TOTAL),
 "net_cashflow_total":float(NET_TOTAL),"monthly_cost_total":float(MONTHLY_TOTAL),
 "payback_years":{sid:float(STORES[sid]["payback"]) for sid in ORDER},
 "rent_ratio_pct6":RATIO_PCT,"run_efficiency":EFF_TXT,
 "per_store":{sid:dict(name=m["site"]["name"],city=m["site"]["city"],grade=m["site"]["grade"],area=m["site"]["area"],
   population=m["site"]["pop"],revenue=float(m["revenue"]),margin=float(m["margin"]),capex=float(m["capex"]),
   annual_opex=float(m["annual_opex"]),gross=float(m["gross"]),net=float(m["net"]),payback=float(m["payback"]),
   rent_ratio_pct6=RATIO_PCT[sid],run_eff=EFF_TXT[sid],submitted=m["submitted"],partial=m["partial"],missing=m["missing"],
   blocked=m["blocked"],delayed=m["delayed"],pass_count=m["pass_count"],failed=m["failed"],
   result=m["result"],level=m["level"],owner=m["owner"],sla=m["sla"],due=m["due"].isoformat()) for sid,m in zip(ORDER,MVALUES)},
 "license_row_total":len(LIC_ALL),"license_status_counts":{k:LIC_STAT[k] for k in ("已办结","办理中","未启动","受阻")},
 "milestone_row_total":len(MIL_ALL),"milestone_status_counts":{k:MIL_STAT[k] for k in ("已完成","进行中","未开始","延误")},
 "material_row_total":len(MAT_ALL),"material_status_counts":{k:MAT_STAT[k] for k in ("已提交","部分提交","缺失")},
 "blocked_license_total":sum(m["blocked"] for m in MVALUES),"delayed_milestone_total":sum(m["delayed"] for m in MVALUES),
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MVALUES),
 "criterion_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "criterion_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "capex_bridge":float(sum(sum(m["budget"]["capex"]) for m in MVALUES)-CAPEX_TOTAL),
 "opex_bridge":float(sum(m["annual_opex"] for m in MVALUES)-OPEX_TOTAL),
 "cashflow_bridge":float(GROSS_TOTAL-OPEX_TOTAL-NET_TOTAL),
 "license_rows":len(LIC_ALL)-len(MVALUES)*LICENSE_TOTAL,
 "milestone_rows":len(MIL_ALL)-len(MVALUES)*MILESTONE_TOTAL,
 "material_rows":len(MAT_ALL)-len(MVALUES)*MATERIAL_TOTAL,
 "license_status_sum":sum(LIC_STAT.values())-len(LIC_ALL),
 "milestone_status_sum":sum(MIL_STAT.values())-len(MIL_ALL),
 "material_status_sum":sum(MAT_STAT.values())-len(MAT_ALL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。"
roles="门店开发专员、区域运营经理、门店筹备经理、零售运营专员、加盟管理专员"
ability_options="开业审批规则执行 ||| 投资回收测算计算 ||| 门槛指标逐项核对 ||| 审批材料齐套性检查 ||| 审批建议与层级判定"

prompt=f"""你是{ENTITY}门店开发专员。公司2026年四季度启动新建直营店批量开业审批，华东/华南共4家候选点位已完成选址、预算、证照、里程碑与材料申报。请以2026-12-15为审批基准日，对4家候选点位逐项核验开业条件，输出《门店开业审批核验报告.xlsx》，供区域总经理、分管副总裁与总经理办公会分级审批使用。

现提供：附件01开业审批任务书与规则（K1~K8门槛指标、审批层级与建议判定规则、应办应交清单）；附件02候选点位与选址评估（4家点位的商圈级别、面积、辐射人口、月租金与目标开业日）；附件03投资预算与经营测算底稿（6项投资成本、5项月度成本、首年营业额与毛利率假设）；附件04证照与里程碑台账（每店6项证照、8个里程碑的办理/排期状态）；附件05审批材料清单与缺口（每店10项应交材料的提交状态）。

请完成：①按K1~K8逐项核对：商圈级别、首年营业额≥800万元、投资回收期≤3.00年、年租金占比≤10%、3km辐射人口≥15万人、证照无受阻、里程碑无延误且开业日不晚于2027-06-30、材料10项全部已提交；②实算投资预算：投资总额=六项成本合计，年运营费用=月成本合计×12，年净现金流=营业额×毛利率-年运营费用，投资回收期=投资总额/年净现金流，年租金占比=月租金×12/营业额；③证照受阻项与里程碑延误项逐店识别；④材料齐套性按已提交数/10判定；⑤按规则判定审批建议：硬指标未达标不予通过、K3~K7未过暂缓、仅材料不齐有条件通过、全部通过给出通过结论；⑥按投资总额判定应报层级（≤300万L1区域总经理、300~500万L2分管副总裁、>500万L3总经理办公会），给出主责岗位、SLA与反馈截止日；⑦完成点位、门槛、建议、层级、证照、里程碑、材料与金额勾稽。

注意：本题只做开业审批核验与层级判定，不做开业后经营预测、加盟商审核或老店搬迁评估。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；4家×8项=32项门槛判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《门店开业审批核验报告》目标结论
（{ENTITY} · 新建直营店批量开业审批 · 审批基准日2026-12-15）

一、总体结论
4家候选点位完成K1~K8共32项门槛核验，通过22项、未通过10项。审批建议为通过1家、有条件通过1家、暂缓1家、不予通过1家；应报层级为L1区域总经理2家、L2分管副总裁1家、L3总经理办公会1家。

二、门槛指标核对
K1商圈级别通过3家（D-04为C级未过）；K2营业额通过3家（D-04为780.00万<800万）；K3投资回收期通过3家（D-04为10.60年>3.00年）；K4年租金占比通过3家（D-04为10.461538%>10%）；K5辐射人口通过3家（D-04为12.4万<15万）；K6证照无受阻通过3家（D-03消防验收备案受阻）；K7里程碑可排通过3家（D-03证照节点延误且开业日2027-07-31超窗）；K8材料齐套仅D-01通过（D-02已提交8/10、D-03为9/10、D-04为7/10）。

三、投资回收测算
投资总额分别为D-01 390.00万、D-02 289.00万、D-03 547.00万、D-04 267.00万，合计1493.00万。年净现金流分别为200.40万、116.80万、229.10万、25.20万，合计571.50万。投资回收期分别为1.95年、2.47年、2.39年、10.60年；年租金占比分别为8.400000%、7.513043%、7.885714%、10.461538%。

四、证照与里程碑
证照24项：已办结10、办理中10、未启动3、受阻1（D-03消防验收备案）。里程碑32项：已完成4、进行中4、未开始23、延误1（D-03证照办理完成节点）。

五、审批建议与层级
D-01杭州滨江（投资390.00万）K1~K8全过→通过，报L2分管副总裁，SLA5天；D-02南京建邺（289.00万）仅K8材料不齐→有条件通过，补齐后报L1区域总经理，SLA10天；D-03广州天河（547.00万）K6/K7/K8未过→暂缓，消防验收复审后重报L3总经理办公会，SLA15天；D-04深圳南山（267.00万）K1/K2/K3/K4/K5/K8未过且回收期>4年→不予通过，报L1层级归档反馈，SLA5天。

六、交付要求
交付物须保留4家逐店K1~K8判定、投资六项成本与五项月成本、年运营费用/毛利/净现金流/回收期/租金占比/月坪效、24项证照与32项里程碑状态、40项材料提交状态、审批建议/层级/主责/SLA/截止日；勾稽表须闭合32项判定、4家建议、三层级、1493.00万投资、571.50万净现金流，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-12-15为审批基准日，开业窗口截止2027-06-30；K1~K8阈值、审批层级分档与建议优先级以附件01为准。",
 "实算投资回收：逐店汇总六项投资成本得投资总额，五项月成本×12得年运营费用，营业额×毛利率-年运营费用得年净现金流，回收期=投资总额/年净现金流，租金占比=月租金×12/营业额。",
 "逐项核对K1~K5：商圈级别、营业额、回收期、租金占比、辐射人口对照阈值判定；同步VLOOKUP点位主数据与预算测算结果。",
 "核对K6~K8：证照台账受阻数=0、里程碑延误数=0且开业日不晚于窗口、材料已提交数=10/10，分别判定。",
 "判定建议与层级：硬指标未达标或回收期>4年不予通过，K3~K7未过暂缓，仅K8不齐有条件通过，全过通过；再按投资总额分档L1/L2/L3并给主责、SLA、截止日。",
 "编制报告与闭合：输出逐店判定、建议、层级与勾稽校验；复核32项判定、4家建议、三层级、证照24项、里程碑32项、材料40项及金额勾稽差均为0。",
]

rubrics=[
 ["开业审批规则执行正确","4家均按K1~K8逐项判定，共32项；通过22项、未通过10项；建议判定遵循不予→暂缓→有条件→通过优先级，不得跳过规则直接给结论","审批规则是本题骨架，门槛口径与建议优先级决定全部下游结论","附件01门槛指标规则/审批层级与建议规则、交付物门槛指标核对/审批建议与层级","K1~K7各通过3家、K8通过1家；判定项32、通过22、未通过10，容差±0","允许调整判定表列顺序，但每项指标、每店结果与证据字段必须可追溯","只给最终建议名单、不列K1~K8逐项判定或用总分替代逐项——规则执行失败"],
 ["投资回收测算计算正确","投资总额=六项成本合计；年运营费用=月成本合计×12；年净现金流=营业额×毛利率-年运营费用；回收期=投资总额/净现金流；租金占比=月租金×12/营业额","回收测算是K2~K4判定的唯一依据，口径错则门槛判定全错","附件03预算测算底稿、交付物投资预算测算","回收期D-01 1.95/D-02 2.47/D-03 2.39/D-04 10.60年；租金占比8.400000%/7.513043%/7.885714%/10.461538%，容差±0.01年/±0.000001","允许保留更多中间列，但五个派生指标口径不得改变","把首批商品重复计入成本、月成本忘乘12、回收期分母用毛利而非净现金流——测算口径错误"],
 ["门槛指标逐项核对完整","4家×8项=32项判定全部给出通过/未通过；K1~K7各通过3家、K8仅D-01通过；D-02仅K8未过、D-03 K6/K7/K8未过、D-04 K1~K5与K8未过","逐项核对是审批质量门禁，任何一项漏判都会改变建议","交付物门槛指标核对、勾稽复算","通过数分布8/7/5/2；合计22通过+10未通过=32，容差±0","允许增设辅助分析列，但八项指标判定必须与阈值一一对应","漏判K8材料项、把K6受阻当办理中、或把开业超窗当可接受——逐项核对失败"],
 ["证照办理状态核对正确","24项证照逐项列示状态；受阻合计1项（D-03消防验收备案）；已办结10、办理中10、未启动3","证照受阻是K6否决性证据，未启动不等于受阻","附件04证照办理台账、交付物证照办理台账/门槛指标核对","受阻=1、办理中不计受阻、未启动不计受阻；K6通过3家仅D-03未过，容差±0","允许补充责任部门与计划办结日分析，但受阻判定必须基于状态字段","把办理中误判为受阻、漏掉D-03受阻项、或把未启动当阻断——证照核对失败"],
 ["里程碑排期核对正确","32项里程碑逐项列示；延误合计1项（D-03证照办理完成节点）；已完成4、进行中4、未开始23；开业日超窗仅D-03（2027-07-31>2027-06-30）","里程碑延误与开业超窗共同决定K7，二者任一即未通过","附件04里程碑排期、交付物里程碑排期/门槛指标核对","延误=1、超窗=1；K7通过3家仅D-03未过，容差±0","允许重排里程碑展示顺序，但计划完成日、状态与开业窗口判定不得改变","只看状态不看日期、漏算D-03开业超窗、或把未开始当延误——里程碑核对失败"],
 ["审批材料齐套性检查正确","40项材料逐项列示提交状态；已提交34、部分提交4、缺失2；齐套仅D-01（10/10），D-02 8/10、D-03 9/10、D-04 7/10","齐套判定按已提交数=10，部分提交与缺失均计未齐套","附件05材料提交台账、交付物材料齐套核对/门槛指标核对","K8通过1家；各店已提交10/8/9/7，容差±0","允许合并同类材料说明，但逐项状态与齐套率不得改变","把部分提交当已提交、漏算缺失项、或齐套率分母用错误基数——齐套检查失败"],
 ["审批建议与层级判定正确","建议四类各1家互斥：D-01通过、D-02有条件通过、D-03暂缓、D-04不予通过；层级D-01报L2、D-02/D-04报L1、D-03报L3","建议优先级不予→暂缓→有条件→通过，层级仅按投资总额分档","交付物审批建议与层级、勾稽复算","建议1/1/1/1；层级L1×2/L2×1/L3×1；回收期>4年触发不予优先于其他未过项，容差±0","允许调整说明措辞，但建议类别、层级与判定依据必须可复算","把暂缓当通过提交、把有条件通过漏列补正要求、或按区域而非金额定层级——判定错误"],
 ["统计闭合、舍入与精度正确","四类建议合计4、三层级合计4、32项判定闭合、证照24/里程碑32/材料40行闭合；金额Decimal+ROUND_HALF_UP两位、百分比6位小数、勾稽差全为0","审计报告必须可复算，勾稽差与精度直接影响审批可信度","附件01统计口径、交付物勾稽复算/审批结论总览","投资总额1493.00万、年净现金流571.50万；回收期两位小数、租金占比六位小数，勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["交付物结构与证据可追溯","交付物9表齐全：逐店K1~K8判定、24项证照、32项里程碑、40项材料、投资测算与勾稽复算；每项判定可回溯至附件02~05对应数据行","审批核验底稿的价值在证据链完整，缺表缺行即不可审计","交付物门槛指标核对/证照办理台账/里程碑排期/材料齐套核对/源数据快照/勾稽复算","32项判定、24证照、32里程碑、40材料行数闭合；勾稽差全为0，容差±0","允许调整列顺序与版式，但每店每项状态与判定证据字段不得缺失","只给汇总结论无明细台账、或判定无附件字段支撑——可追溯性失败"],
 ["批次治理洞察与排期建议（加分项）","提出至少1条基于实算结果的治理建议，如优先推进D-01报L2、D-02补齐2项材料、D-03消防验收复审后重报L3、D-04归档并复盘C级商圈准入","加分项考察把核验底稿转化为批次决策与排期建议的能力","交付物审批结论总览、审批建议与层级、勾稽复算","建议必须引用具体店号、金额、回收期或材料缺口，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或复盘超窗点位筛选标准","只复述结论、无数据支撑，或建议绕过门槛直接放行——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店开业筹备工作流","s3":"提交门店开业审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年连锁零售门店开发与开业筹备经验，主导过直营店批量开业审批与加盟/直营双线扩张项目；熟悉新店选址评估、投资预算测算、证照办理矩阵、里程碑排期、门槛指标核对、审批材料齐套性检查与分级审批层级判定；能够把点位级证据台账转化为可审计、可复算、可执行的开业审批核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_开业审批任务书与规则.xlsx；附件02_候选点位与选址评估.xlsx；附件03_投资预算与经营测算底稿.xlsx；附件04_证照与里程碑台账.xlsx；附件05_审批材料清单与缺口.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为开业审批核验不是单表状态检查。附件01固化K1~K8门槛、审批层级分档、建议优先级与应办应交清单；附件02提供4家点位的商圈、面积、人口、租金与开业日等选址事实；附件03提供六项投资成本、五项月度成本与营业额/毛利率测算输入；附件04提供每店6项证照与8个里程碑的办理/排期状态；附件05提供每店10项应交材料的提交状态。缺任一附件，门槛判定、回收测算、齐套率或层级判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"门店开业审批核验报告.xlsx（deliverables/，9个工作表：审批结论总览/投资预算测算/证照办理台账/里程碑排期/材料齐套核对/门槛指标核对/审批建议与层级/勾稽复算/源数据快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出基准日、窗口、阈值与汇总结论；投资预算测算保留4家六项成本、五项月成本与回收期/租金占比/月坪效；证照与里程碑台账保留24项证照和32项节点状态；材料核对保留40项提交状态与分店齐套率；门槛指标核对保留4家×8项判定；审批建议与层级给出建议、层级、主责、SLA与截止日；勾稽复算闭合全部计数与金额；源数据快照保存点位主数据。该底稿是分级审批与补正通知的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店筹备经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="开业审批规则执行 \\|\\|\\| 投资回收测算计算 \\|\\|\\| 门槛指标逐项核对 \\|\\|\\| 审批材料齐套性检查 \\|\\|\\| 审批建议与层级判定 [5/5]"
task_md=f'''---
title: 提交门店开业审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年四季度新建直营店批量开业审批。审批基准日2026-12-15，开业窗口截止2027-06-30，对象是华东/华南4家新建直营店候选点位（杭州滨江、南京建邺、广州天河、深圳南山）。任务链路为选址评估→投资预算测算→证照办理状态→里程碑排期→门槛指标K1~K8逐项核对→审批材料齐套性→审批建议与层级判定→勾稽闭合。

## 与同波其他题区隔

- 本题是**新建直营店批量开业审批**（T1），与同 s3 的加盟店开业审批（T2，加盟商资质+形象物料+督导签字链）和老店搬迁改造开业审批（T3，存量客户迁移+系统切换+停业窗口）场景、审批要素与责任链完全不同。
- 本题只做**开业审批核验与层级判定**，不做开业后经营预测、不做加盟商准入审核、不做老店迁移评估。
- 核心证据是K1~K8门槛、24项证照、32项里程碑、40项材料与投资回收测算。
- 审批建议为通过/有条件通过/暂缓/不予通过四类；层级为L1/L2/L3三级，仅按投资总额分档。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 共享契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 点位：4家；门槛：8项/家；判定项：32项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项。
- 最终建议：通过{CNT["通过"]}、有条件通过{CNT["有条件通过"]}、暂缓{CNT["暂缓"]}、不予通过{CNT["不予通过"]}，合计{sum(CNT.values())}。
- 层级：L1×{LEVEL_CNT["L1"]}、L2×{LEVEL_CNT["L2"]}、L3×{LEVEL_CNT["L3"]}。
- 门槛通过数：K1 {CRIT_PASS["K1"]}、K2 {CRIT_PASS["K2"]}、K3 {CRIT_PASS["K3"]}、K4 {CRIT_PASS["K4"]}、K5 {CRIT_PASS["K5"]}、K6 {CRIT_PASS["K6"]}、K7 {CRIT_PASS["K7"]}、K8 {CRIT_PASS["K8"]}。
- 回收测算：投资总额{CAPEX_TOTAL:.2f}万、年净现金流{NET_TOTAL:.2f}万；回收期{PAYBACK_TXT["D-01"]}/{PAYBACK_TXT["D-02"]}/{PAYBACK_TXT["D-03"]}/{PAYBACK_TXT["D-04"]}年。
- 证照24项：已办结{LIC_STAT["已办结"]}、办理中{LIC_STAT["办理中"]}、未启动{LIC_STAT["未启动"]}、受阻{LIC_STAT["受阻"]}；里程碑32项：已完成{MIL_STAT["已完成"]}、进行中{MIL_STAT["进行中"]}、未开始{MIL_STAT["未开始"]}、延误{MIL_STAT["延误"]}；材料40项：已提交{MAT_STAT["已提交"]}、部分提交{MAT_STAT["部分提交"]}、缺失{MAT_STAT["缺失"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_开业审批任务书与规则.xlsx、附件02_候选点位与选址评估.xlsx、附件03_投资预算与经营测算底稿.xlsx、附件04_证照与里程碑台账.xlsx、附件05_审批材料清单与缺口.xlsx
- `deliverables/`（1）：门店开业审批核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交门店开业审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 场景 | 新建直营店批量开业审批：4家华东/华南候选点位K1~K8门槛核对、投资回收测算、证照/里程碑/材料状态、审批建议与层级判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：开业审批规则执行、投资回收测算计算、门槛指标逐项核对、审批材料齐套性检查、审批建议与层级判定。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 审批基准日：2026-12-15；开业窗口截止：2027-06-30。
- 对象：4家新建直营店候选点位（D-01杭州滨江、D-02南京建邺、D-03广州天河、D-04深圳南山）。
- 门槛：K1商圈级别、K2营业额≥800万、K3回收期≤3.00年、K4租金占比≤10%、K5人口≥15万、K6证照无受阻、K7里程碑无延误且开业不超窗、K8材料10项全提交。
- 建议优先级：不予通过（硬指标未达标或回收期>4年）→暂缓（K3~K7未过）→有条件通过（仅K8不齐）→通过。
- 层级：投资≤300万L1区域总经理、300~500万L2分管副总裁、>500万L3总经理办公会。

## 与同波题目的实质区隔

本题是 T1「新建直营店批量开业审批」P1题，与同 s3 的 T2 加盟店开业审批（加盟商资质、统一形象/物料/培训考核、区域督导签字链）和 T3 老店搬迁改造开业审批（存量客户迁移、系统切换、停业窗口、双轨期成本）在场景、审批要素与责任链上完全不同：本题对象是公司自建直营点位，证据是选址/预算/证照/里程碑/材料台账，判定是门槛逐项+层级分档；不涉及加盟商审核、客户迁移或系统切换。

## 关键数字（stats.json实算）

- 结论：通过{CNT["通过"]}、有条件通过{CNT["有条件通过"]}、暂缓{CNT["暂缓"]}、不予通过{CNT["不予通过"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：通过={ids_text["通过"]}；有条件={ids_text["有条件通过"]}；暂缓={ids_text["暂缓"]}；不予={ids_text["不予通过"]}。
- 要件：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_CRIT}；通过数分布为8项{PASS_COUNT_DIST[8]}家、7项{PASS_COUNT_DIST[7]}家、5项{PASS_COUNT_DIST[5]}家、2项{PASS_COUNT_DIST[2]}家。
- 门槛：K1~K7各通过{CRIT_PASS["K1"]}家，K8通过{CRIT_PASS["K8"]}家。
- 测算：投资总额{CAPEX_TOTAL:.2f}万（D-01 {float(STORES['D-01']['capex']):.2f}/D-02 {float(STORES['D-02']['capex']):.2f}/D-03 {float(STORES['D-03']['capex']):.2f}/D-04 {float(STORES['D-04']['capex']):.2f}）；年净现金流合计{NET_TOTAL:.2f}万。
- 回收期：{PAYBACK_TXT["D-01"]}/{PAYBACK_TXT["D-02"]}/{PAYBACK_TXT["D-03"]}/{PAYBACK_TXT["D-04"]}年；租金占比{RATIO_PCT["D-01"]}/{RATIO_PCT["D-02"]}/{RATIO_PCT["D-03"]}/{RATIO_PCT["D-04"]}。
- 证照：24项=已办结{LIC_STAT["已办结"]}+办理中{LIC_STAT["办理中"]}+未启动{LIC_STAT["未启动"]}+受阻{LIC_STAT["受阻"]}；里程碑：32项=已完成{MIL_STAT["已完成"]}+进行中{MIL_STAT["进行中"]}+未开始{MIL_STAT["未开始"]}+延误{MIL_STAT["延误"]}；材料：40项=已提交{MAT_STAT["已提交"]}+部分提交{MAT_STAT["部分提交"]}+缺失{MAT_STAT["缺失"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_开业审批任务书与规则.xlsx、附件02_候选点位与选址评估.xlsx、附件03_投资预算与经营测算底稿.xlsx、附件04_证照与里程碑台账.xlsx、附件05_审批材料清单与缺口.xlsx
- deliverables/：门店开业审批核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"approval_base_date":BASE_DATE.isoformat(),"open_deadline":OPEN_DEADLINE.isoformat(),
 "rev_min_wan":float(REV_MIN),"payback_max_years":float(PAYBACK_MAX),"payback_reject_years":float(PAYBACK_REJECT),
 "rent_ratio_max":float(RENT_RATIO_MAX),"pop_min_wan":float(POP_MIN),"material_total":MATERIAL_TOTAL,
 "license_total":LICENSE_TOTAL,"milestone_total":MILESTONE_TOTAL,"grades_pass":sorted(GRADES_PASS),
 "store_summary":{sid:dict(name=m["site"]["name"],result=m["result"],level=m["level"],pass_count=m["pass_count"],failed=m["failed"],capex=float(m["capex"]),payback=float(m["payback"]),owner=m["owner"],sla=m["sla"],due=m["due"].isoformat()) for sid,m in zip(ORDER,MVALUES)},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"criterion_pass_total":TOTAL_PASS,"capex_total":stats["capex_total"],"net_cashflow_total":stats["net_cashflow_total"]},ensure_ascii=False))
