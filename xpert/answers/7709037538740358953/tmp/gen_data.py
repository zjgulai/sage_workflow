#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037538740358953 泉州/湖州童装产业带集中入驻审批批次。"""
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

TID = "7709037538740358953"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 12, 15)
BATCH_CLOSE = date(2026, 12, 21)
MATERIAL_COMPILE_DUE = date(2026, 12, 16)
BATCH_CODE = "CQIB-20261215"
BASE_DEPOSIT = Decimal("100000.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def fm(x): return f"{float(x):,.2f}"

# id,企业,城市,子类目,接收日,年产量,员工数,申报认证等级,
# 证照剩余,经营范围匹配,法定代表一致,产业带证明剩余,地址一致,生产场地证据,
# 商标/授权类型,授权链完整,质检报告天数,安全标准覆盖,附件针检完整,
# 工厂审核分,产能证据一致,溯源记录完整,重大处罚,侵权记录,税务正常,
# 轻微质量瑕疵,产业带材料不一致,缺失非关键材料
MERCHANT_ROWS = [
 ("QZ-01","泉州鲤城童心服饰有限公司","泉州","儿童针织套装","2026-12-01",720000,150,"核心认证",720,1,1,500,1,1,"自有商标",1,120,1,1,95,1,1,0,0,1,0,0,0),
 ("QZ-02","泉州丰泽棉羽童装有限公司","泉州","儿童外套","2026-12-02",420000,85,"标准认证",600,1,1,300,1,1,"一级授权",1,210,1,1,88,1,1,0,0,1,1,0,1),
 ("QZ-03","泉州晋江童趣织造有限公司","泉州","婴幼儿爬服","2026-12-02",180000,40,"一般备案",540,1,1,280,1,1,"二级授权",1,180,1,1,84,1,1,0,0,1,0,0,0),
 ("QZ-04","泉州石狮小贝服装有限公司","泉州","儿童家居服","2026-12-03",60000,18,"未认证",400,1,1,0,0,0,"一级授权",0,240,1,1,82,1,1,0,0,1,0,2,2),
 ("QZ-05","泉州南安星童服饰有限公司","泉州","儿童T恤","2026-12-03",650000,130,"标准认证",690,1,1,450,1,1,"自有商标",1,150,1,1,93,1,1,0,0,1,1,0,0),
 ("QZ-06","泉州惠安童梦制衣有限公司","泉州","儿童裤装","2026-12-04",300000,70,"标准认证",560,1,1,320,1,1,"一级授权",1,330,1,0,86,1,1,0,0,1,2,0,1),
 ("QZ-07","泉州安溪禾童服装有限公司","泉州","儿童卫衣","2026-12-05",100000,30,"一般备案",480,1,1,200,1,1,"二级授权",0,190,1,1,82,1,1,0,0,1,0,0,2),
 ("QZ-08","泉州永春初童服饰有限公司","泉州","婴幼儿连体衣","2026-12-05",75000,20,"未认证",390,1,1,0,1,1,"无有效授权",0,260,1,1,80,1,1,0,0,1,0,1,2),
 ("QZ-09","泉州德化彩童制衣有限公司","泉州","儿童羽绒服","2026-12-06",260000,60,"标准认证",520,1,1,310,1,1,"一级授权",1,410,1,1,83,1,1,0,0,1,1,0,2),
 ("QZ-10","泉州台商暖童服装有限公司","泉州","儿童内衣","2026-12-07",120000,28,"一般备案",450,1,1,80,1,1,"二级授权",0,220,1,1,78,1,0,0,0,1,1,0,1),
 ("HZ-01","湖州织里云童服饰有限公司","湖州","儿童针织衫","2026-12-01",620000,125,"核心认证",710,1,1,420,1,1,"自有商标",1,160,1,1,94,1,1,0,0,1,0,0,0),
 ("HZ-02","湖州吴兴童芯制衣有限公司","湖州","儿童牛仔服","2026-12-02",280000,65,"标准认证",580,1,1,290,1,1,"一级授权",1,240,1,1,89,1,1,0,0,1,1,0,1),
 ("HZ-03","湖州南浔幼童服饰有限公司","湖州","婴幼儿哈衣","2026-12-03",150000,35,"一般备案",500,1,1,230,1,1,"二级授权",1,350,1,1,81,1,1,0,0,1,0,0,0),
 ("HZ-04","湖州长兴贝童服装有限公司","湖州","儿童睡衣","2026-12-04",50000,15,"未认证",170,1,1,0,1,1,"一级授权",1,180,1,1,85,1,1,0,0,1,0,1,1),
 ("HZ-05","湖州德清童悦服饰有限公司","湖州","儿童运动服","2026-12-05",610000,122,"一般备案",660,1,1,430,1,1,"自有商标",1,140,1,1,92,1,1,0,0,1,0,0,0),
 ("HZ-06","湖州安吉木童制衣有限公司","湖州","儿童校服","2026-12-06",270000,62,"标准认证",530,1,1,280,1,1,"一级授权",1,300,1,1,79,1,1,0,0,1,1,0,2),
 ("HZ-07","湖州织里星禾童装有限公司","湖州","儿童打底裤","2026-12-07",90000,26,"一般备案",420,1,1,80,1,1,"二级授权",1,200,1,1,84,1,1,0,0,1,0,0,2),
 ("HZ-08","湖州吴兴童行服饰有限公司","湖州","儿童棉衣","2026-12-08",82000,25,"一般备案",440,1,1,220,0,1,"二级授权",1,210,1,1,83,1,1,0,0,1,0,2,0),
 ("HZ-09","湖州南浔小雨服装有限公司","湖州","儿童背心","2026-12-09",40000,12,"未认证",380,1,0,0,1,1,"一级授权",0,380,0,1,76,0,1,0,1,0,2,2,4),
 ("HZ-10","湖州长兴童盾制衣有限公司","湖州","儿童夹克","2026-12-10",255000,61,"标准认证",490,1,1,270,1,1,"一级授权",1,230,1,1,87,1,1,1,0,1,0,0,0),
]

MISSING_MATERIALS = {
 "QZ-02":["M5"], "QZ-04":["M2","M3"], "QZ-06":["M4"], "QZ-07":["M2","M3"],
 "QZ-08":["M2","M3"], "QZ-09":["M4","M6"], "QZ-10":["M2"],
 "HZ-02":["M5"], "HZ-04":["M1"], "HZ-06":["M5","M6"], "HZ-07":["M2","M6"],
 "HZ-09":["M1","M3","M4","M5"],
}
MATERIAL_NAMES = {
 "M1":"主体资格材料", "M2":"产业带证明", "M3":"商标授权链", "M4":"产品质检报告",
 "M5":"供应能力证明", "M6":"合规信用证明", "M7":"保证金核定表", "M8":"审批路由单",
}
SCALE_COEFF = {"小微":D("0.80"), "成长":D("1.00"), "规模":D("1.20"), "龙头":D("1.40")}
BELT_COEFF = {"核心认证":D("0.70"), "标准认证":D("0.85"), "一般备案":D("0.95"), "未认证":D("1.00"), "未通过核验":D("1.00")}
RISK_SURCHARGE = {"低":D("0.00"), "中":D("5000.00"), "高":D("10000.00")}
SLA_ROUTE = {"一级审批":2, "二级审批":4, "三级审批":6}
RESULT_ORDER = ["准予入驻", "有条件通过", "补正复审", "不予准入"]
GRADE_ORDER = ["A", "B", "C", "D"]
ROUTE_ORDER = ["一级审批", "二级审批", "三级审批"]
TIER_ORDER = ["小微", "成长", "规模", "龙头"]
RISK_ORDER = ["低", "中", "高"]
CITY_ORDER = ["泉州", "湖州"]
QITEMS = [
 ("Q1", "主体资格", 20, 15, "证照剩余≥180天8分、经营范围匹配6分、法定代表一致6分"),
 ("Q2", "产业带证明", 15, 12, "证明剩余≥90天8分、地址一致4分、生产场地证据3分"),
 ("Q3", "品牌授权", 15, 9, "自有商标15分；一级授权12分；二级授权9分；授权链不完整扣6分"),
 ("Q4", "产品质检", 20, 15, "报告≤365天8分、儿童服装安全标准覆盖7分、附件针检完整5分"),
 ("Q5", "供应能力", 15, 10, "工厂审核分档7/5/3/0分、产能一致5分、溯源完整3分"),
 ("Q6", "合规信用", 15, 10, "无重大处罚7分、无侵权5分、税务正常3分"),
]
CRITICAL_ITEMS = {"Q1", "Q4", "Q6"}
ACTION = {
 "准予入驻":"编制开户付款提交包；按核定保证金生成缴款通知",
 "有条件通过":"附条件提交审批；缴款前完成整改承诺与复核证据",
 "补正复审":"发送补正清单；材料齐后重新进入分级审批",
 "不予准入":"编制不予准入说明；归档证据并关闭申请",
}
ROUTE_OWNER = {"一级审批":"入驻审核专员", "二级审批":"招商经理", "三级审批":"招商总监"}

def scale_tier(output, employees):
    if output >= 600000 and employees >= 120: return "龙头"
    if output >= 250000 and employees >= 60: return "规模"
    if output >= 80000 and employees >= 25: return "成长"
    return "小微"

def calc_row(row):
    (mid,company,city,subcat,received,output,employees,claimed_cert,
     license_days,scope_match,legalrep,cert_days,address_match,production_evidence,
     trademark_type,auth_chain,report_age,standard_cover,accessory_test,
     factory_score,capacity_consistent,traceability,major_penalties,infringements,tax_normal,
     quality_minor_defects,belt_inconsistencies,missing_docs) = row
    q1 = (8 if license_days >= 180 else 0) + (6 if scope_match else 0) + (6 if legalrep else 0)
    q2 = (8 if cert_days >= 90 else 0) + (4 if address_match else 0) + (3 if production_evidence else 0)
    base_tm = {"自有商标":15, "一级授权":12, "二级授权":9, "无有效授权":0}[trademark_type]
    q3 = base_tm if trademark_type == "自有商标" or auth_chain else max(base_tm - 6, 0)
    q4 = (8 if report_age <= 365 else 0) + (7 if standard_cover else 0) + (5 if accessory_test else 0)
    q5 = (7 if factory_score >= 90 else 5 if factory_score >= 80 else 3 if factory_score >= 70 else 0) + (5 if capacity_consistent else 0) + (3 if traceability else 0)
    q6 = (7 if major_penalties == 0 else 0) + (5 if infringements == 0 else 0) + (3 if tax_normal else 0)
    qs = {"Q1":q1, "Q2":q2, "Q3":q3, "Q4":q4, "Q5":q5, "Q6":q6}
    score = sum(qs.values())
    item_pass = {qid: qs[qid] >= threshold for qid,_name,_full,threshold,_desc in QITEMS}
    critical_count = sum(1 for qid in CRITICAL_ITEMS if not item_pass[qid])
    grade = "D" if critical_count or score < 60 else "A" if score >= 90 else "B" if score >= 75 else "C"
    risk_score = 3*quality_minor_defects + 4*belt_inconsistencies + 2*missing_docs + 5*infringements + 10*major_penalties
    risk = "低" if risk_score <= 3 else "中" if risk_score <= 8 else "高"
    if critical_count or score < 60:
        conclusion = "不予准入"
    elif missing_docs >= 2 or belt_inconsistencies >= 2:
        conclusion = "补正复审"
    elif score >= 85 and risk == "低":
        conclusion = "准予入驻"
    elif score >= 70 and risk in ("低", "中"):
        conclusion = "有条件通过"
    else:
        conclusion = "补正复审"
    tier = scale_tier(output, employees)
    effective_cert = claimed_cert if q2 >= 12 else "未通过核验"
    scale_base = money(BASE_DEPOSIT * SCALE_COEFF[tier])
    adjusted = money(scale_base * BELT_COEFF[effective_cert])
    benefit = money(scale_base - adjusted)
    surcharge = money(RISK_SURCHARGE[risk])
    deposit = money(adjusted + surcharge)
    if conclusion == "不予准入" or risk == "高" or deposit >= D("130000.00") or tier == "龙头":
        route = "三级审批"
    elif conclusion in ("有条件通过", "补正复审") or grade in ("B", "C") or deposit >= D("100000.00"):
        route = "二级审批"
    else:
        route = "一级审批"
    missing_codes = MISSING_MATERIALS.get(mid, [])
    assert len(missing_codes) == missing_docs, (mid, missing_codes, missing_docs)
    received_date = dt(received)
    age = (FREEZE - received_date).days
    sla = SLA_ROUTE[route]
    due = FREEZE + timedelta(days=sla)
    failed_items = [qid for qid,_n,_f,_t,_d in QITEMS if not item_pass[qid]]
    reasons = []
    if critical_count: reasons.append("关键资质项未过")
    if score < 60: reasons.append("资质总分低于60")
    if missing_docs >= 2: reasons.append("缺失材料≥2项")
    if belt_inconsistencies >= 2: reasons.append("产业带材料不一致≥2处")
    if risk == "中": reasons.append("中风险附加复核")
    if risk == "高": reasons.append("高风险升级审批")
    if not reasons: reasons.append("证据齐套且风险低")
    return dict(id=mid,company=company,city=city,subcat=subcat,received=received_date,output=output,employees=employees,
        claimed_cert=claimed_cert,license_days=license_days,scope_match=scope_match,legalrep=legalrep,cert_days=cert_days,
        address_match=address_match,production_evidence=production_evidence,trademark_type=trademark_type,auth_chain=auth_chain,
        report_age=report_age,standard_cover=standard_cover,accessory_test=accessory_test,factory_score=factory_score,
        capacity_consistent=capacity_consistent,traceability=traceability,major_penalties=major_penalties,infringements=infringements,
        tax_normal=tax_normal,quality_minor_defects=quality_minor_defects,belt_inconsistencies=belt_inconsistencies,
        missing_docs=missing_docs,missing_codes=missing_codes,q1=q1,q2=q2,q3=q3,q4=q4,q5=q5,q6=q6,qs=qs,
        item_pass=item_pass,item_pass_count=sum(item_pass.values()),item_fail_count=6-sum(item_pass.values()),
        score=score,critical_count=critical_count,grade=grade,risk_score=risk_score,risk=risk,conclusion=conclusion,
        tier=tier,effective_cert=effective_cert,scale_base=scale_base,adjusted_deposit=deposit-adjusted+benefit*0,
        policy_adjusted=adjusted,policy_benefit=benefit,risk_surcharge=surcharge,deposit=deposit,
        receivable=deposit if conclusion in ("准予入驻","有条件通过") else D("0.00"),
        suspended=deposit if conclusion in ("补正复审","不予准入") else D("0.00"),
        route=route,sla_days=sla,due_date=due,application_age=age,owner=ROUTE_OWNER[route],action=ACTION[conclusion],
        priority={"三级审批":1,"二级审批":2,"一级审批":3}[route],failed_items=failed_items,reason="；".join(reasons),
        required_docs=8,submitted_docs=8-missing_docs)

MERCHANTS = [calc_row(r) for r in MERCHANT_ROWS]
assert len(MERCHANTS) == 20
CNT = Counter(m["conclusion"] for m in MERCHANTS)
GRADE_CNT = Counter(m["grade"] for m in MERCHANTS)
ROUTE_CNT = Counter(m["route"] for m in MERCHANTS)
RISK_CNT = Counter(m["risk"] for m in MERCHANTS)
TIER_CNT = Counter(m["tier"] for m in MERCHANTS)
CERT_CNT = Counter(m["effective_cert"] for m in MERCHANTS)
CITY_CNT = Counter(m["city"] for m in MERCHANTS)
QPASS = {qid:sum(1 for m in MERCHANTS if m["item_pass"][qid]) for qid,_n,_f,_t,_d in QITEMS}
QFAIL = {qid:len(MERCHANTS)-QPASS[qid] for qid,_n,_f,_t,_d in QITEMS}
ITEM_PASS_TOTAL = sum(m["item_pass_count"] for m in MERCHANTS)
ITEM_FAIL_TOTAL = sum(m["item_fail_count"] for m in MERCHANTS)
SCORES = [m["score"] for m in MERCHANTS]
AGES = [m["application_age"] for m in MERCHANTS]
MISSING_TOTAL = sum(m["missing_docs"] for m in MERCHANTS)
REQUIRED_TOTAL = sum(m["required_docs"] for m in MERCHANTS)
SUBMITTED_TOTAL = sum(m["submitted_docs"] for m in MERCHANTS)
DEP = dict(
    scale_base=sum((m["scale_base"] for m in MERCHANTS), D("0.00")),
    benefit=sum((m["policy_benefit"] for m in MERCHANTS), D("0.00")),
    adjusted=sum((m["policy_adjusted"] for m in MERCHANTS), D("0.00")),
    surcharge=sum((m["risk_surcharge"] for m in MERCHANTS), D("0.00")),
    final=sum((m["deposit"] for m in MERCHANTS), D("0.00")),
    receivable=sum((m["receivable"] for m in MERCHANTS), D("0.00")),
    suspended=sum((m["suspended"] for m in MERCHANTS), D("0.00")),
)
assert {s:CNT[s] for s in RESULT_ORDER} == {"准予入驻":6,"有条件通过":4,"补正复审":6,"不予准入":4}
assert {g:GRADE_CNT[g] for g in GRADE_ORDER} == {"A":10,"B":4,"C":2,"D":4}
assert {r:ROUTE_CNT[r] for r in ROUTE_ORDER} == {"一级审批":2,"二级审批":9,"三级审批":9}
assert {r:RISK_CNT[r] for r in RISK_ORDER} == {"低":6,"中":11,"高":3}
assert {t:TIER_CNT[t] for t in TIER_ORDER} == {"小微":4,"成长":6,"规模":6,"龙头":4}
assert QPASS == {"Q1":18,"Q2":13,"Q3":15,"Q4":18,"Q5":18,"Q6":18}
assert ITEM_PASS_TOTAL == 100 and ITEM_FAIL_TOTAL == 20
assert (DEP["scale_base"],DEP["benefit"],DEP["adjusted"],DEP["surcharge"],DEP["final"],DEP["receivable"],DEP["suspended"]) == (D("2200000.00"),D("235000.00"),D("1965000.00"),D("85000.00"),D("2050000.00"),D("1064000.00"),D("986000.00"))
assert DEP["scale_base"] - DEP["benefit"] == DEP["adjusted"]
assert DEP["adjusted"] + DEP["surcharge"] == DEP["final"]
assert DEP["receivable"] + DEP["suspended"] == DEP["final"]
assert MISSING_TOTAL == 21 and REQUIRED_TOTAL == 160 and SUBMITTED_TOTAL == 139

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
sheet_table(wb,"批次任务书",f"{ENTITY} · 童装产业带集中入驻审批批次任务书",["项目","内容"],[
 ["审核主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","2026年12月泉州/湖州童装产业带集中入驻批次"],["批次编码",BATCH_CODE],["冻结时点","2026-12-15 18:00"],["集中审批硬截止","2026-12-21"],["对象","20家童装产业带商家；泉州与湖州两个来源地，同一童装产业带集中批次"],["输出","童装产业带集中入驻审批报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"资质评分规则",f"{ENTITY} · 入驻资质六项评分规则",["要件","名称","满分","通过线","执行口径"],[list(x) for x in QITEMS],[10,20,10,10,104])
sheet_table(wb,"结论判定规则",f"{ENTITY} · 审批结论判定规则",["规则","口径","优先级"],[
 ["关键项否决","主体资格、产品质检、合规信用任一低于通过线，或总分低于60分，判定不予准入","1"],
 ["补正复审","非关键材料缺失≥2项或产业带材料不一致≥2处，先补正复审","2"],
 ["准予入驻","关键项全过、总分≥85且风险等级为低","3"],
 ["有条件通过","关键项全过、总分≥70且风险等级为低或中，但不满足准予入驻","4"],
 ["其余情形","未达到上述分支但关键项未否决时，判定补正复审","5"],
],[18,100,12])
sheet_table(wb,"风险评分规则",f"{ENTITY} · 风险分与风险等级",["风险因子","分值","等级口径"],[
 ["轻微质量瑕疵","每处3分","低风险≤3分"],["产业带材料不一致","每处4分","中风险4-8分"],["缺失非关键材料","每项2分","高风险≥9分"],["侵权记录","每条5分","风险等级用于审批结论、保证金附加和审批分级"],["重大处罚","每次10分","重大处罚同时影响合规信用关键项"]],[24,22,80])
wb.save(os.path.join(ATT,"附件01_产业带入驻审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商家申请主档",f"{ENTITY} · 泉州/湖州童装商家申请主档",["商家ID","企业名称","城市","子类目","申请接收日","年产童装件数","员工数","产业带证明申报等级"],
 [[m["id"],m["company"],m["city"],m["subcat"],m["received"],m["output"],m["employees"],m["claimed_cert"]] for m in MERCHANTS],
 [12,30,10,18,14,16,10,18],{5:"yyyy-mm-dd",6:INT,7:INT},
 ["年产量与员工数为规模分档原始证据；本附件不给出分档结果。"])
sheet_table(wb,"批次范围",f"{ENTITY} · 集中入驻批次范围",["项目","内容"],[
 ["产业带范围","泉州、湖州童装产业带；均归属童装单一产业带集中批次"],["类目边界","仅童装及婴幼儿服装子类目，不混入食品、用品、玩具等其他母婴类目"],["批次窗口","2026-12-01至2026-12-10接收，2026-12-15冻结证据"],["提交边界","本批只完成入驻审批提交，不执行开店、商品上架或货款结算"]],[24,104])
wb.save(os.path.join(ATT,"附件02_泉州湖州童装商家申请主档.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"资质证据台账",f"{ENTITY} · 资质材料与审核证据台账",["商家ID","证照剩余天数","经营范围匹配","法定代表一致","产业带证明剩余天数","地址一致","生产场地证据","商标/授权类型","授权链完整","质检报告天数","安全标准覆盖","附件针检完整","工厂审核分","产能证据一致","溯源记录完整","重大处罚次数","侵权记录次数","税务状态正常","轻微质量瑕疵","产业带材料不一致","缺失非关键材料"],
 [[m["id"],m["license_days"],m["scope_match"],m["legalrep"],m["cert_days"],m["address_match"],m["production_evidence"],m["trademark_type"],m["auth_chain"],m["report_age"],m["standard_cover"],m["accessory_test"],m["factory_score"],m["capacity_consistent"],m["traceability"],m["major_penalties"],m["infringements"],m["tax_normal"],m["quality_minor_defects"],m["belt_inconsistencies"],m["missing_docs"]] for m in MERCHANTS],
 [12,14,14,14,18,10,14,16,12,14,14,14,12,14,14,14,12,14,14,16,16],{2:INT,3:INT,4:INT,5:INT,6:INT,7:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT},
 ["1=证据符合/完整/正常，0=不符合/缺失/异常；本附件只列原始证据。"])
sheet_table(wb,"材料缺失索引",f"{ENTITY} · 非关键材料缺失索引",["商家ID","缺失材料代码","缺失材料名称"],
 [[mid,code,MATERIAL_NAMES[code]] for mid,codes in sorted(MISSING_MATERIALS.items()) for code in codes],
 [14,16,30],None,["缺失索引用于批次材料编制；代码M7/M8为平台内部表单，不由商家提交。"])
wb.save(os.path.join(ATT,"附件03_资质材料与审核证据台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"保证金政策参数",f"{ENTITY} · 产业带优惠与规模分档政策参数",["参数类型","档位","门槛/条件","系数或金额"],[
 ["类目基准","童装","集中入驻批次统一基准",100000.00],
 ["规模系数","小微","年产量<80000件或员工<25人",0.80],["规模系数","成长","年产量≥80000件且员工≥25人",1.00],["规模系数","规模","年产量≥250000件且员工≥60人",1.20],["规模系数","龙头","年产量≥600000件且员工≥120人",1.40],
 ["产业带优惠系数","核心认证","Q2产业带证明达到通过线",0.70],["产业带优惠系数","标准认证","Q2产业带证明达到通过线",0.85],["产业带优惠系数","一般备案","Q2产业带证明达到通过线",0.95],["产业带优惠系数","未通过核验","Q2未达到通过线或未认证",1.00],
 ["风险附加","低","风险分≤3",0.00],["风险附加","中","风险分4-8",5000.00],["风险附加","高","风险分≥9",10000.00],
],[18,18,58,18],{4:NUM2},["核定公式：ROUND(类目基准×规模系数×有效产业带优惠系数,2)+风险附加；有效认证以Q2复算为准。"])
sheet_table(wb,"规模原始证据",f"{ENTITY} · 商家规模分档原始证据",["商家ID","年产童装件数","员工数","申报认证等级"],
 [[m["id"],m["output"],m["employees"],m["claimed_cert"]] for m in MERCHANTS],[14,18,12,18],{2:INT,3:INT},
 ["本表不预设规模分档结果；分档须在交付物中按门槛复算。"])
sheet_table(wb,"勾稽口径",f"{ENTITY} · 保证金勾稽口径",["项目","口径","闭合要求"],[
 ["规模基准","类目基准×规模系数","规模基准合计-产业带优惠金额=优惠后保证金合计"],["产业带优惠","规模基准-优惠后保证金","只给Q2通过的有效认证档位"],["风险附加","按风险等级加固定金额","优惠后保证金+风险附加=核定保证金"],["收款状态","准予入驻/有条件通过为应收","应收+暂缓=核定保证金"],["精度","Decimal+ROUND_HALF_UP保留2位","所有桥接差=0.00"]],[20,66,58])
wb.save(os.path.join(ATT,"附件04_规模分档与保证金政策台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批分级矩阵",f"{ENTITY} · 审批分级路由矩阵",["审批分级","触发条件","主责岗位","SLA天数"],[
 ["一级审批","非龙头、非不予准入、低/中风险、资质A级、核定保证金<100000元且无补正/条件","入驻审核专员",2],
 ["二级审批","有条件通过、补正复审、资质B/C级或核定保证金≥100000元，且未触发三级","招商经理",4],
 ["三级审批","不予准入、高风险、龙头规模或核定保证金≥130000元","招商总监",6],
],[16,92,18,12],{4:INT},["三级条件任一命中即升级；否则按二级条件；均不命中才走一级。"])
sheet_table(wb,"集中SLA",f"{ENTITY} · 集中审核SLA矩阵",["节点","截止要求","责任说明"],[
 ["证据冻结","2026-12-15 18:00","冻结后新增材料只进入补正复审，不改写本批原始证据"],["批次材料编制","2026-12-16","按8项提交包目录完成逐户索引"],["一级审批","冻结日后2个自然日","入驻审核专员终审"],["二级审批","冻结日后4个自然日","招商经理复核"],["三级审批","冻结日后6个自然日","招商总监审批"],["集中硬截止","2026-12-21","所有分级审批截止日均不得晚于该日"]],[22,30,86])
sheet_table(wb,"提交包目录",f"{ENTITY} · 批次提交材料目录",["代码","材料名称","责任来源","提交要求"],[
 ["M1","主体资格材料","商家","营业执照、经营范围、法定代表一致性"],["M2","产业带证明","商家/园区","认证或备案证明、地址与生产场地证据"],["M3","商标授权链","商家","商标注册证或授权链路"],["M4","产品质检报告","商家","儿童服装安全标准、附件与针检项目"],["M5","供应能力证明","商家","工厂审核、产能与溯源证据"],["M6","合规信用证明","商家/平台","处罚、侵权、税务信用记录"],["M7","保证金核定表","平台","规模系数、优惠系数、风险附加与勾稽"],["M8","审批路由单","平台","分级触发条件、主责岗位、SLA截止日"]],[10,24,18,78])
wb.save(os.path.join(ATT,"附件05_审批分级路由与集中SLA矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审批结论总览"
ws.cell(1,1,f"{ENTITY} · 童装产业带集中入驻审批报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"证据冻结日",FREEZE,"yyyy-mm-dd"),(4,"集中审批硬截止",BATCH_CLOSE,"yyyy-mm-dd"),(5,"批次材料编制截止",MATERIAL_COMPILE_DUE,"yyyy-mm-dd"),
 (6,"类目基准保证金",float(BASE_DEPOSIT),NUM2),(7,"批次编码",BATCH_CODE,None),(8,"产业带范围","泉州/湖州童装产业带集中批次",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["核验商家数",("=COUNTA('资质逐项审核'!A4:A23)",20),"泉州10家、湖州10家"],
 ["资质判定项",("=B12*6",120),"20家×6项资质"],
 ["资质项通过数",("=SUM('资质逐项审核'!AP4:AP23)",ITEM_PASS_TOTAL),"六项通过标记合计"],
 ["准予入驻",("=COUNTIF('资质逐项审核'!$AO$4:$AO$23,\"准予入驻\")",CNT["准予入驻"]),"可进入开户付款提交"],
 ["有条件通过",("=COUNTIF('资质逐项审核'!$AO$4:$AO$23,\"有条件通过\")",CNT["有条件通过"]),"附条件提交"],
 ["补正复审",("=COUNTIF('资质逐项审核'!$AO$4:$AO$23,\"补正复审\")",CNT["补正复审"]),"材料补齐后复审"],
 ["不予准入",("=COUNTIF('资质逐项审核'!$AO$4:$AO$23,\"不予准入\")",CNT["不予准入"]),"关键项否决"],
 ["结论合计",("=SUM(B15:B18)",20),"四类互斥"],
 ["一级审批",("=COUNTIF('审批分级SLA'!$G$4:$G$23,\"一级审批\")",ROUTE_CNT["一级审批"]),"SLA T+2"],
 ["二级审批",("=COUNTIF('审批分级SLA'!$G$4:$G$23,\"二级审批\")",ROUTE_CNT["二级审批"]),"SLA T+4"],
 ["三级审批",("=COUNTIF('审批分级SLA'!$G$4:$G$23,\"三级审批\")",ROUTE_CNT["三级审批"]),"SLA T+6"],
 ["规模基准保证金",("='保证金核定'!H24",float(DEP["scale_base"])),"类目基准×规模系数"],
 ["产业带优惠金额",("='保证金核定'!K24",float(DEP["benefit"])),"有效认证优惠"],
 ["优惠后保证金",("='保证金核定'!J24",float(DEP["adjusted"])),"基准-优惠"],
 ["风险附加保证金",("='保证金核定'!M24",float(DEP["surcharge"])),"风险等级附加"],
 ["核定保证金总额",("='保证金核定'!N24",float(DEP["final"])),"优惠后+风险附加"],
 ["准入应收保证金",("='保证金核定'!Q24",float(DEP["receivable"])),"准予+有条件"],
 ["应交材料",("=SUM('资质逐项审核'!AR4:AR23)",REQUIRED_TOTAL),"20家×8项"],
 ["已交材料",("=SUM('资质逐项审核'!AS4:AS23)",SUBMITTED_TOTAL),"缺失21项"],
 ["材料齐备率",("=B30/B29",SUBMITTED_TOTAL/REQUIRED_TOTAL),"已交/应交"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1):
        fmt = PCT6 if i==31 and j==2 else NUM2 if j==2 and i in (23,24,25,26,27,28) else INT if j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[28,32,58]); wrap_all(ws,1)

# Qualification detail sheet
ws=wb.create_sheet("资质逐项审核")
headers=["商家ID","企业名称","城市","申请接收日","年产童装件数","员工数","申报认证等级","证照剩余天数","经营范围匹配","法定代表一致","产业带证明剩余天数","地址一致","生产场地证据","商标/授权类型","授权链完整","质检报告天数","安全标准覆盖","附件针检完整","工厂审核分","产能证据一致","溯源记录完整","重大处罚次数","侵权记录次数","税务状态正常","轻微质量瑕疵","产业带材料不一致","缺失非关键材料","申请滞留天数","规模分档","Q1主体资格分","Q2产业带证明分","Q3品牌授权分","Q4产品质检分","Q5供应能力分","Q6合规信用分","资质总分","关键项未过数","资质等级","风险分","风险等级","审批结论","资质项通过数","资质项未过数","应交材料数","已交材料数","材料齐备率","Q1通过","Q2通过","Q3通过","Q4通过","Q5通过","Q6通过"]
ws.cell(1,1,f"{ENTITY} · 20家商家资质逐项审核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MERCHANTS,4):
    vals=[
      m["id"],m["company"],m["city"],m["received"],m["output"],m["employees"],m["claimed_cert"],m["license_days"],m["scope_match"],m["legalrep"],m["cert_days"],m["address_match"],m["production_evidence"],m["trademark_type"],m["auth_chain"],m["report_age"],m["standard_cover"],m["accessory_test"],m["factory_score"],m["capacity_consistent"],m["traceability"],m["major_penalties"],m["infringements"],m["tax_normal"],m["quality_minor_defects"],m["belt_inconsistencies"],m["missing_docs"],
      (f"='审批结论总览'!$B$3-D{row}",m["application_age"]),
      (f'=IF(AND(E{row}>=600000,F{row}>=120),"龙头",IF(AND(E{row}>=250000,F{row}>=60),"规模",IF(AND(E{row}>=80000,F{row}>=25),"成长","小微")))',m["tier"]),
      (f'=IF(H{row}>=180,8,0)+IF(I{row}=1,6,0)+IF(J{row}=1,6,0)',m["q1"]),
      (f'=IF(K{row}>=90,8,0)+IF(L{row}=1,4,0)+IF(M{row}=1,3,0)',m["q2"]),
      (f'=IF(N{row}="自有商标",15,IF(N{row}="一级授权",IF(O{row}=1,12,6),IF(N{row}="二级授权",IF(O{row}=1,9,3),0)))',m["q3"]),
      (f'=IF(P{row}<=365,8,0)+IF(Q{row}=1,7,0)+IF(R{row}=1,5,0)',m["q4"]),
      (f'=IF(S{row}>=90,7,IF(S{row}>=80,5,IF(S{row}>=70,3,0)))+IF(T{row}=1,5,0)+IF(U{row}=1,3,0)',m["q5"]),
      (f'=IF(V{row}=0,7,0)+IF(W{row}=0,5,0)+IF(X{row}=1,3,0)',m["q6"]),
      (f'=SUM(AD{row}:AI{row})',m["score"]),
      (f'=IF(AD{row}<15,1,0)+IF(AG{row}<15,1,0)+IF(AI{row}<10,1,0)',m["critical_count"]),
      (f'=IF(OR(AK{row}>0,AJ{row}<60),"D",IF(AJ{row}>=90,"A",IF(AJ{row}>=75,"B","C")))',m["grade"]),
      (f'=3*Y{row}+4*Z{row}+2*AA{row}+5*W{row}+10*V{row}',m["risk_score"]),
      (f'=IF(AM{row}<=3,"低",IF(AM{row}<=8,"中","高"))',m["risk"]),
      (f'=IF(OR(AK{row}>0,AJ{row}<60),"不予准入",IF(OR(AA{row}>=2,Z{row}>=2),"补正复审",IF(AND(AJ{row}>=85,AN{row}="低"),"准予入驻",IF(AND(AJ{row}>=70,OR(AN{row}="低",AN{row}="中")),"有条件通过","补正复审"))))',m["conclusion"]),
      (f'=SUM(AU{row}:AZ{row})',m["item_pass_count"]),
      (f'=6-AP{row}',m["item_fail_count"]),
      8,
      (f'=AR{row}-AA{row}',m["submitted_docs"]),
      (f'=AS{row}/AR{row}',m["submitted_docs"]/8),
      (f'=IF(AD{row}>=15,1,0)',1 if m["item_pass"]["Q1"] else 0),
      (f'=IF(AE{row}>=12,1,0)',1 if m["item_pass"]["Q2"] else 0),
      (f'=IF(AF{row}>=9,1,0)',1 if m["item_pass"]["Q3"] else 0),
      (f'=IF(AG{row}>=15,1,0)',1 if m["item_pass"]["Q4"] else 0),
      (f'=IF(AH{row}>=10,1,0)',1 if m["item_pass"]["Q5"] else 0),
      (f'=IF(AI{row}>=10,1,0)',1 if m["item_pass"]["Q6"] else 0),
    ]
    fmts={4:"yyyy-mm-dd",5:INT,6:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT,26:INT,27:INT,28:INT,30:INT,31:INT,32:INT,33:INT,34:INT,35:INT,36:INT,37:INT,39:INT,42:INT,43:INT,44:INT,45:INT,46:PCT6,47:INT,48:INT,49:INT,50:INT,51:INT,52:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,25,1,"合计",bold=True)
for col,val in [(27,MISSING_TOTAL),(36,sum(SCORES)),(37,sum(m["critical_count"] for m in MERCHANTS)),(39,sum(m["risk_score"] for m in MERCHANTS)),(42,ITEM_PASS_TOTAL),(43,ITEM_FAIL_TOTAL),(44,REQUIRED_TOTAL),(45,SUBMITTED_TOTAL)]:
    L=get_column_letter(col); put(ws,25,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
autowidth(ws,[12,30,10,14,14,10,16,14,12,12,18,10,14,16,12,14,14,14,12,14,14,14,12,14,14,16,16,12,12,14,16,14,14,14,14,12,12,10,10,10,14,12,12,12,12,14,10,10,10,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Deposit sheet
ws=wb.create_sheet("保证金核定")
dh=["商家ID","城市","规模分档","申报认证等级","Q2产业带证明分","有效认证等级","规模系数","规模基准保证金","产业带优惠系数","优惠后保证金","产业带优惠金额","风险等级","风险附加保证金","核定保证金","审批结论","收款状态","准入应收保证金","单笔勾稽差","暂缓核定金额"]
ws.cell(1,1,f"{ENTITY} · 产业带优惠+规模分档保证金核定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MERCHANTS):
    row=idx+4; src=idx+4
    vals=[
      (f"='资质逐项审核'!A{src}",m["id"]),(f"='资质逐项审核'!C{src}",m["city"]),(f"='资质逐项审核'!AC{src}",m["tier"]),(f"='资质逐项审核'!G{src}",m["claimed_cert"]),(f"='资质逐项审核'!AE{src}",m["q2"]),
      (f'=IF(E{row}>=12,D{row},"未通过核验")',m["effective_cert"]),
      (f'=IF(C{row}="龙头",1.4,IF(C{row}="规模",1.2,IF(C{row}="成长",1,0.8)))',float(SCALE_COEFF[m["tier"]])),
      (f"=ROUND('审批结论总览'!$B$6*G{row},2)",float(m["scale_base"])),
      (f'=IF(F{row}="核心认证",0.7,IF(F{row}="标准认证",0.85,IF(F{row}="一般备案",0.95,1)))',float(BELT_COEFF[m["effective_cert"]])),
      (f'=ROUND(H{row}*I{row},2)',float(m["policy_adjusted"])),
      (f'=ROUND(H{row}-J{row},2)',float(m["policy_benefit"])),
      (f"='资质逐项审核'!AN{src}",m["risk"]),
      (f'=IF(L{row}="低",0,IF(L{row}="中",5000,10000))',float(m["risk_surcharge"])),
      (f'=ROUND(J{row}+M{row},2)',float(m["deposit"])),
      (f"='资质逐项审核'!AO{src}",m["conclusion"]),
      (f'=IF(OR(O{row}="准予入驻",O{row}="有条件通过"),"准入后应收","暂不收取")',"准入后应收" if m["receivable"]>0 else "暂不收取"),
      (f'=IF(P{row}="准入后应收",N{row},0)',float(m["receivable"])),
      (f'=ROUND(H{row}-K{row}-J{row},2)',0.0),
      (f'=IF(P{row}="暂不收取",N{row},0)',float(m["suspended"])),
    ]
    fmts={7:'0.00',8:NUM2,9:'0.00',10:NUM2,11:NUM2,13:NUM2,14:NUM2,17:NUM2,18:NUM2,19:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"合计",bold=True)
for col,val in [(8,float(DEP["scale_base"])),(10,float(DEP["adjusted"])),(11,float(DEP["benefit"])),(13,float(DEP["surcharge"])),(14,float(DEP["final"])),(17,float(DEP["receivable"])),(18,0.0),(19,float(DEP["suspended"]))]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}23)",val),fmt=NUM2,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
dchecks=[
 ("优惠桥接","=H24-K24",float(DEP["adjusted"]),"=J24",float(DEP["adjusted"]),"规模基准-优惠金额=优惠后保证金"),
 ("风险桥接","=J24+M24",float(DEP["final"]),"=N24",float(DEP["final"]),"优惠后+风险附加=核定保证金"),
 ("收款桥接","=Q24+S24",float(DEP["final"]),"=N24",float(DEP["final"]),"准入应收+暂缓=核定保证金"),
 ("单笔勾稽","=SUM(R4:R23)",0.0,"=0",0.0,"逐户规模基准-优惠金额-优惠后=0"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(dchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,12,16,16,16,10,16,14,16,16,10,16,16,14,14,16,14,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Approval routing and SLA sheet
ws=wb.create_sheet("审批分级SLA")
ah=["商家ID","审批结论","资质等级","风险等级","规模分档","核定保证金","审批分级","SLA天数","审批截止日","集中硬截止","SLA余量天数","申请滞留天数","主责岗位","执行动作","队列优先级","材料缺失数","材料补齐截止","批次提交包编号"]
ws.cell(1,1,f"{ENTITY} · 审批分级路由与集中SLA队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MERCHANTS):
    row=idx+4; src=idx+4
    vals=[
      (f"='资质逐项审核'!A{src}",m["id"]),(f"='资质逐项审核'!AO{src}",m["conclusion"]),(f"='资质逐项审核'!AL{src}",m["grade"]),(f"='资质逐项审核'!AN{src}",m["risk"]),(f"='资质逐项审核'!AC{src}",m["tier"]),(f"='保证金核定'!N{src}",float(m["deposit"])),
      (f'=IF(OR(B{row}="不予准入",D{row}="高",E{row}="龙头",F{row}>=130000),"三级审批",IF(OR(B{row}="有条件通过",B{row}="补正复审",C{row}="B",C{row}="C",F{row}>=100000),"二级审批","一级审批"))',m["route"]),
      (f'=IF(G{row}="一级审批",2,IF(G{row}="二级审批",4,6))',m["sla_days"]),
      (f"='审批结论总览'!$B$3+H{row}",float(to_excel(m["due_date"]))),
      (f"='审批结论总览'!$B$4",float(to_excel(BATCH_CLOSE))),
      (f'=J{row}-I{row}',(BATCH_CLOSE-m["due_date"]).days),
      (f"='资质逐项审核'!AB{src}",m["application_age"]),
      (f'=IF(G{row}="一级审批","入驻审核专员",IF(G{row}="二级审批","招商经理","招商总监"))',m["owner"]),
      (f'=IF(B{row}="准予入驻","{ACTION["准予入驻"]}",IF(B{row}="有条件通过","{ACTION["有条件通过"]}",IF(B{row}="补正复审","{ACTION["补正复审"]}","{ACTION["不予准入"]}")))',m["action"]),
      (f'=IF(G{row}="三级审批",1,IF(G{row}="二级审批",2,3))',m["priority"]),
      (f"='资质逐项审核'!AA{src}",m["missing_docs"]),
      (f'=IF(P{row}=0,\'审批结论总览\'!$B$3,\'审批结论总览\'!$B$3+4)',float(to_excel(FREEZE if m["missing_docs"]==0 else FREEZE+timedelta(days=4)))),
      f"{BATCH_CODE}-{idx+1:02d}",
    ]
    fmts={6:NUM2,8:INT,9:"yyyy-mm-dd",10:"yyyy-mm-dd",11:INT,12:INT,15:INT,16:INT,17:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,27,1,"审批分级分布",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["审批分级","数量","占比","SLA天数"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,r in enumerate(ROUTE_ORDER,29):
    put(ws,row,1,r); put(ws,row,2,(f'=COUNTIF($G$4:$G$23,A{row})',ROUTE_CNT[r]),fmt=INT); put(ws,row,3,(f'=B{row}/20',ROUTE_CNT[r]/20),fmt=PCT6); put(ws,row,4,SLA_ROUTE[r],fmt=INT)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B29:B31)",20),fmt=INT,bold=True); put(ws,32,3,("=SUM(C29:C31)",1.0),fmt=PCT6,bold=True)
put(ws,34,1,"SLA闭合",bold=True); put(ws,34,2,("=MIN(K4:K23)",0),fmt=INT); put(ws,34,3,("=MAX(I4:I23)",float(to_excel(BATCH_CLOSE))),fmt="yyyy-mm-dd"); put(ws,34,4,("=COUNTA(A4:A23)",20),fmt=INT)
autowidth(ws,[12,14,10,10,12,16,12,10,14,14,12,14,16,68,12,12,14,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# Statistics and closure sheet
ws=wb.create_sheet("批次统计勾稽")
ws.cell(1,1,f"{ENTITY} · 批次统计与勾稽闭合").font=TF; ws.merge_cells("A1:H1")
ids_by_result={s:"、".join(m["id"] for m in MERCHANTS if m["conclusion"]==s) for s in RESULT_ORDER}
ids_by_grade={g:"、".join(m["id"] for m in MERCHANTS if m["grade"]==g) for g in GRADE_ORDER}
ids_by_route={r:"、".join(m["id"] for m in MERCHANTS if m["route"]==r) for r in ROUTE_ORDER}
ids_by_tier={t:"、".join(m["id"] for m in MERCHANTS if m["tier"]==t) for t in TIER_ORDER}
put(ws,3,1,"审批结论分布",bold=True); ws.merge_cells("A3:E3")
for j,h in enumerate(["结论","数量","占比","商家ID","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
for row,s in enumerate(RESULT_ORDER,5):
    vals=[s,(f'=COUNTIF(\'资质逐项审核\'!$AO$4:$AO$23,A{row})',CNT[s]),(f'=B{row}/20',CNT[s]/20),ids_by_result[s],"四类互斥；关键项否决优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,9,1,"合计",bold=True); put(ws,9,2,("=SUM(B5:B8)",20),fmt=INT,bold=True); put(ws,9,3,("=SUM(C5:C8)",1.0),fmt=PCT6,bold=True)
put(ws,12,1,"资质等级分布",bold=True); ws.merge_cells("A12:E12")
for j,h in enumerate(["等级","数量","占比","商家ID","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
for row,g in enumerate(GRADE_ORDER,14):
    vals=[g,(f'=COUNTIF(\'资质逐项审核\'!$AL$4:$AL$23,A{row})',GRADE_CNT[g]),(f'=B{row}/20',GRADE_CNT[g]/20),ids_by_grade[g],"A≥90；B≥75；C≥60；关键项未过或<60为D"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,18,1,"合计",bold=True); put(ws,18,2,("=SUM(B14:B17)",20),fmt=INT,bold=True)
put(ws,21,1,"审批分级分布",bold=True); ws.merge_cells("A21:E21")
for j,h in enumerate(["分级","数量","占比","商家ID","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
for row,r in enumerate(ROUTE_ORDER,23):
    vals=[r,(f'=COUNTIF(\'审批分级SLA\'!$G$4:$G$23,A{row})',ROUTE_CNT[r]),(f'=B{row}/20',ROUTE_CNT[r]/20),ids_by_route[r],"三级条件优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,26,1,"合计",bold=True); put(ws,26,2,("=SUM(B23:B25)",20),fmt=INT,bold=True)
put(ws,29,1,"规模分档分布",bold=True); ws.merge_cells("A29:E29")
for j,h in enumerate(["规模","数量","占比","商家ID","说明"],1): put(ws,30,j,h,bold=True,fill=HDR)
for row,t in enumerate(TIER_ORDER,31):
    vals=[t,(f'=COUNTIF(\'资质逐项审核\'!$AC$4:$AC$23,A{row})',TIER_CNT[t]),(f'=B{row}/20',TIER_CNT[t]/20),ids_by_tier[t],"年产量与员工数双门槛"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B31:B34)",20),fmt=INT,bold=True)
put(ws,38,1,"资质项统计",bold=True); ws.merge_cells("A38:G38")
for j,h in enumerate(["要件","名称","满分","通过线","通过数","未通过数","通过率"],1): put(ws,39,j,h,bold=True,fill=HDR)
qflag_col={"Q1":"AU","Q2":"AV","Q3":"AW","Q4":"AX","Q5":"AY","Q6":"AZ"}
for row,(qid,name,full,threshold,desc) in enumerate(QITEMS,40):
    col=qflag_col[qid]
    vals=[qid,name,full,threshold,(f"=SUM('资质逐项审核'!${col}$4:${col}$23)",QPASS[qid]),(f'=20-E{row}',QFAIL[qid]),(f'=E{row}/20',QPASS[qid]/20)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==7 else INT if j in (3,4,5,6) else None)
put(ws,46,1,"合计",bold=True); put(ws,46,5,("=SUM(E40:E45)",ITEM_PASS_TOTAL),fmt=INT,bold=True); put(ws,46,6,("=SUM(F40:F45)",ITEM_FAIL_TOTAL),fmt=INT,bold=True); put(ws,46,7,("=E46/120",ITEM_PASS_TOTAL/120),fmt=PCT6,bold=True)
put(ws,49,1,"闭合校验",bold=True); ws.merge_cells("A49:G49")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,50,j,h,bold=True,fill=HDR)
checks=[
 ("结论计数闭合","=B9",20,"=20",20,"四类结论合计=商家数"),
 ("等级计数闭合","=B18",20,"=20",20,"A/B/C/D合计=商家数"),
 ("分级计数闭合","=B26",20,"=20",20,"三级路由合计=商家数"),
 ("规模计数闭合","=B35",20,"=20",20,"四档规模合计=商家数"),
 ("资质项闭合","=E46+F46",120,"=20*6",120,"通过+未通过=120项"),
 ("材料闭合","=SUM('资质逐项审核'!AS4:AS23)+SUM('资质逐项审核'!AA4:AA23)",REQUIRED_TOTAL,"=SUM('资质逐项审核'!AR4:AR23)",REQUIRED_TOTAL,"已交+缺失=应交"),
 ("保证金优惠桥","='保证金核定'!H24-'保证金核定'!K24",float(DEP["adjusted"]),"='保证金核定'!J24",float(DEP["adjusted"]),"基准-优惠=优惠后"),
 ("保证金风险桥","='保证金核定'!J24+'保证金核定'!M24",float(DEP["final"]),"='保证金核定'!N24",float(DEP["final"]),"优惠后+附加=核定"),
 ("保证金收款桥","='保证金核定'!Q24+'保证金核定'!S24",float(DEP["final"]),"='保证金核定'!N24",float(DEP["final"]),"应收+暂缓=核定"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,51):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[18,22,12,12,12,14,56]); wrap_all(ws,1)

# Material checklist sheet
ws=wb.create_sheet("提交材料清单")
mh=["商家ID","企业名称","缺失材料数","材料状态","M1主体资格","M2产业带证明","M3商标授权","M4产品质检","M5供应能力","M6合规信用","M7保证金核定表","M8审批路由单","应交合计","已交合计","缺失合计","齐备率","补正动作"]
ws.cell(1,1,f"{ENTITY} · 批次提交材料清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MERCHANTS):
    row=idx+4; src=idx+4
    flags=[0 if f"M{k}" in m["missing_codes"] else 1 for k in range(1,7)] + [1,1]
    assert sum(flags) == m["submitted_docs"]
    vals=[
      (f"='资质逐项审核'!A{src}",m["id"]),(f"='资质逐项审核'!B{src}",m["company"]),(f"='资质逐项审核'!AA{src}",m["missing_docs"]),
      (f'=IF(C{row}=0,"齐套",IF(C{row}<=2,"轻微缺件","严重缺件"))',"齐套" if m["missing_docs"]==0 else "轻微缺件" if m["missing_docs"]<=2 else "严重缺件"),
    ] + flags + [
      (f'=COUNTA(E{row}:L{row})',m["required_docs"]),(f'=SUM(E{row}:L{row})',m["submitted_docs"]),(f'=M{row}-N{row}',m["missing_docs"]),(f'=N{row}/M{row}',m["submitted_docs"]/8),
      (f'=IF(C{row}=0,"编入正式提交包",IF(C{row}<=2,"发出补正清单并保留批次位","升级材料异常并暂停提交"))',"编入正式提交包" if m["missing_docs"]==0 else "发出补正清单并保留批次位" if m["missing_docs"]<=2 else "升级材料异常并暂停提交"),
    ]
    fmts={3:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,25,1,"合计",bold=True)
for col,val in [(3,MISSING_TOTAL),(13,REQUIRED_TOTAL),(14,SUBMITTED_TOTAL),(15,MISSING_TOTAL)]:
    L=get_column_letter(col); put(ws,25,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
put(ws,27,1,"材料闭合",bold=True); put(ws,27,2,("=N25+O25",REQUIRED_TOTAL),fmt=INT); put(ws,27,3,("=M25",REQUIRED_TOTAL),fmt=INT); put(ws,27,4,(f"=ROUND(B27-C27,2)",0),fmt=INT); put(ws,27,5,(f'=IF(ABS(D27)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,30,12,14,12,14,12,12,12,12,16,14,10,10,10,12,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# Boundary cases sheet
ws=wb.create_sheet("边界判例复核")
bh=["判例","商家ID","证据值A","证据值B/对照","判定/差异","复核结论","专业说明"]
ws.cell(1,1,f"{ENTITY} · 关键边界判例复核").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
bcases=[
 ("同为龙头满分但认证等级不同","QZ-05",("='保证金核定'!N8",119000.0),("='保证金核定'!N4",98000.0),(f'=ROUND(C4-D4,2)',21000.0),"标准认证比核心认证多缴21000.00元","同规模同质证下，产业带认证等级直接改变保证金"),
 ("一般备案龙头触发高额线","HZ-05",("='保证金核定'!H18",140000.0),("='保证金核定'!N18",133000.0),(f'=ROUND(C5-D5,2)',7000.0),"优惠后仍达130000.00元三级审批条件","规模基准140000.00元，一般备案优惠7000.00元"),
 ("总分87但质检关键项未过","QZ-09",("='资质逐项审核'!AJ12",87),("='资质逐项审核'!AG12",12),("='资质逐项审核'!AO12","不予准入"),"报告410天导致Q4=12<15","总分不能抵消关键项否决"),
 ("总分79但证照关键项未过","HZ-04",("='资质逐项审核'!AJ17",79),("='资质逐项审核'!AD17",12),("='资质逐项审核'!AO17","不予准入"),"证照剩余170天导致Q1=12<15","主体资格是关键门槛"),
 ("总分88但合规关键项未过","HZ-10",("='资质逐项审核'!AJ23",88),("='资质逐项审核'!AI23",8),("='资质逐项审核'!AO23","不予准入"),"重大处罚导致Q6=8<10","合规信用是一票关键项"),
 ("总分93但缺件进入补正","HZ-06",("='资质逐项审核'!AJ19",93),("='资质逐项审核'!AA19",2),("='资质逐项审核'!AO19","补正复审"),"缺失材料2项阻断直接入驻","高资质分不能替代批次材料齐套"),
 ("C级仍可有条件通过","QZ-10",("='资质逐项审核'!AJ13",73),("='资质逐项审核'!AL13","C"),("='资质逐项审核'!AO13","有条件通过"),"关键项全过且风险中","C级不等同不予准入"),
 ("Q2未过线使优惠失效","HZ-08",("='资质逐项审核'!AE21",11),("='保证金核定'!F21","未通过核验"),("='保证金核定'!N21",105000.0),"申报一般备案但有效认证为未通过核验","地址不一致导致Q2=11<12，优惠系数升为1.00"),
]
for row,case in enumerate(bcases,4):
    for j,v in enumerate(case,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4,5) and isinstance(v,tuple) and not isinstance(v[1],str) else None)
autowidth(ws,[28,12,18,22,24,40,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# Audit notes and source snapshot
ws=wb.create_sheet("审核说明")
ws.cell(1,1,f"{ENTITY} · 审核说明与源数据快照").font=TF; ws.merge_cells("A1:R1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("批次边界","泉州/湖州童装产业带集中入驻批次；单一童装产业带，不是常规月度混合类目批次"),
 ("资质评分","六项满分100；Q1/Q4/Q6为关键项，关键项未过直接不予准入"),
 ("产业带优惠","Q2达到12分才承认申报认证等级；否则按未通过核验，优惠系数1.00"),
 ("规模分档","年产量与员工数双门槛；龙头/规模/成长/小微系数1.40/1.20/1.00/0.80"),
 ("保证金公式","ROUND(100000×规模系数×有效优惠系数,2)+风险附加；Decimal+ROUND_HALF_UP保留2位"),
 ["审批结论","关键项否决优先；缺件或不一致优先补正；低风险高分准予；中风险达到70分可有条件通过"],
 ["审批分级","不予准入/高风险/龙头/保证金≥130000元升三级；条件、补正、B/C级或保证金≥100000元为二级；其余一级"],
 ["集中SLA","一级T+2、二级T+4、三级T+6，硬截止2026-12-21；材料编制截止2026-12-16"],
 ["统计","百分比格式0.000000%；计数、材料和保证金桥接差均为0"],
 ["平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"],
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(16,1,"规模分档政策快照").font=TF; ws.merge_cells("A16:D16")
for j,h in enumerate(["规模","年产量门槛","员工门槛","系数"],1): put(ws,17,j,h,bold=True,fill=HDR)
for row,(tier,outp,emp,coef) in enumerate([("龙头",600000,120,1.40),("规模",250000,60,1.20),("成长",80000,25,1.00),("小微",0,0,0.80)],18):
    for j,v in enumerate([tier,outp,emp,coef],1): put(ws,row,j,v,fmt=INT if j in (2,3) else '0.00' if j==4 else None)
ws.cell(24,1,"产业带优惠系数快照").font=TF; ws.merge_cells("A24:C24")
for j,h in enumerate(["有效认证等级","系数","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
for row,(cert,coef) in enumerate([("核心认证",0.70),("标准认证",0.85),("一般备案",0.95),("未通过核验",1.00)],26):
    put(ws,row,1,cert); put(ws,row,2,coef,fmt='0.00'); put(ws,row,3,"Q2达到通过线才使用申报档位")
ws.cell(32,1,"商家源数据快照（附件02/03合并只读镜像）").font=TF; ws.merge_cells("A32:R32")
snap_headers=["商家ID","企业名称","城市","子类目","申请接收日","年产量","员工数","申报认证","证照天数","证明天数","商标类型","报告天数","工厂审核分","重大处罚","侵权","轻微瑕疵","材料不一致","缺失材料"]
for j,h in enumerate(snap_headers,1): put(ws,33,j,h,bold=True,fill=HDR)
for row,m in enumerate(MERCHANTS,34):
    vals=[m["id"],m["company"],m["city"],m["subcat"],m["received"],m["output"],m["employees"],m["claimed_cert"],m["license_days"],m["cert_days"],m["trademark_type"],m["report_age"],m["factory_score"],m["major_penalties"],m["infringements"],m["quality_minor_defects"],m["belt_inconsistencies"],m["missing_docs"]]
    fmts={5:"yyyy-mm-dd",6:INT,7:INT,9:INT,10:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[22,30,12,18,14,14,10,16,12,12,16,12,14,12,10,12,14,12]); wrap_all(ws,1)

# Save and independent readback validation.
name="童装产业带集中入驻审批报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute conclusions and guarantee bridge from read-back cells.
qual=wv["资质逐项审核"]; depws=wv["保证金核定"]
for idx,m in enumerate(MERCHANTS,4):
    expected="不予准入" if qual.cell(idx,37).value>0 or qual.cell(idx,36).value<60 else "补正复审" if qual.cell(idx,27).value>=2 or qual.cell(idx,26).value>=2 else "准予入驻" if qual.cell(idx,36).value>=85 and qual.cell(idx,40).value=="低" else "有条件通过" if qual.cell(idx,36).value>=70 and qual.cell(idx,40).value in ("低","中") else "补正复审"
    assert expected == qual.cell(idx,41).value,(idx,expected,qual.cell(idx,41).value)
assert all(depws.cell(r,4).value == 0 for r in range(28,32))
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
ids_text={s:"、".join(m["id"] for m in MERCHANTS if m["conclusion"]==s) for s in RESULT_ORDER}
grade_ids={g:"、".join(m["id"] for m in MERCHANTS if m["grade"]==g) for g in GRADE_ORDER}
route_ids={r:"、".join(m["id"] for m in MERCHANTS if m["route"]==r) for r in ROUTE_ORDER}
tier_ids={t:"、".join(m["id"] for m in MERCHANTS if m["tier"]==t) for t in TIER_ORDER}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MERCHANTS))) for s in RESULT_ORDER}
GRADE_PCT={g:pct6(D(GRADE_CNT[g])/D(len(MERCHANTS))) for g in GRADE_ORDER}
ROUTE_PCT={r:pct6(D(ROUTE_CNT[r])/D(len(MERCHANTS))) for r in ROUTE_ORDER}
QPASS_PCT={qid:pct6(D(QPASS[qid])/D(len(MERCHANTS))) for qid,_n,_f,_t,_d in QITEMS}
TODAY=date.today().isoformat()
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MERCHANTS),
 "grade_count":sum(GRADE_CNT.values())-len(MERCHANTS),
 "route_count":sum(ROUTE_CNT.values())-len(MERCHANTS),
 "tier_count":sum(TIER_CNT.values())-len(MERCHANTS),
 "qualification_items":(ITEM_PASS_TOTAL+ITEM_FAIL_TOTAL)-len(MERCHANTS)*6,
 "materials":SUBMITTED_TOTAL+MISSING_TOTAL-REQUIRED_TOTAL,
 "deposit_preference_bridge":float(DEP["scale_base"]-DEP["benefit"]-DEP["adjusted"]),
 "deposit_risk_bridge":float(DEP["adjusted"]+DEP["surcharge"]-DEP["final"]),
 "deposit_collection_bridge":float(DEP["receivable"]+DEP["suspended"]-DEP["final"]),
 "deposit_row_bridge":float(sum((m["scale_base"]-m["policy_benefit"]-m["policy_adjusted"] for m in MERCHANTS),D("0.00"))),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "merchant_total":len(MERCHANTS),"city_counts":{c:CITY_CNT[c] for c in CITY_ORDER},
 "qualification_item_count":6,"qualification_evaluations":len(MERCHANTS)*6,"qualification_item_pass_total":ITEM_PASS_TOTAL,"qualification_item_fail_total":ITEM_FAIL_TOTAL,
 "qualification_pass_counts":QPASS,"qualification_fail_counts":QFAIL,"qualification_pass_pct6":QPASS_PCT,
 "qualification_score_total":sum(SCORES),"qualification_score_avg":sum(SCORES)/len(SCORES),"qualification_score_min":min(SCORES),"qualification_score_max":max(SCORES),
 "grade_counts":{g:GRADE_CNT[g] for g in GRADE_ORDER},"grade_ids":{g:grade_ids[g].split("、") if grade_ids[g] else [] for g in GRADE_ORDER},"grade_pct6":GRADE_PCT,
 "risk_counts":{r:RISK_CNT[r] for r in RISK_ORDER},"risk_score_total":sum(m["risk_score"] for m in MERCHANTS),"risk_score_avg":sum(m["risk_score"] for m in MERCHANTS)/len(MERCHANTS),
 "conclusion_counts":{s:CNT[s] for s in RESULT_ORDER},"conclusion_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},"conclusion_pct6":RESULT_PCT,
 "route_counts":{r:ROUTE_CNT[r] for r in ROUTE_ORDER},"route_ids":{r:route_ids[r].split("、") if route_ids[r] else [] for r in ROUTE_ORDER},"route_pct6":ROUTE_PCT,
 "scale_tier_counts":{t:TIER_CNT[t] for t in TIER_ORDER},"scale_tier_ids":{t:tier_ids[t].split("、") if tier_ids[t] else [] for t in TIER_ORDER},
 "effective_cert_counts":dict(CERT_CNT),"critical_fail_merchants":sum(1 for m in MERCHANTS if m["critical_count"]>0),"critical_item_failures":sum(m["critical_count"] for m in MERCHANTS),
 "application_age_min":min(AGES),"application_age_max":max(AGES),"application_age_sum":sum(AGES),"application_age_avg":sum(AGES)/len(AGES),
 "material_required_total":REQUIRED_TOTAL,"material_missing_total":MISSING_TOTAL,"material_submitted_total":SUBMITTED_TOTAL,"material_ready_rate":SUBMITTED_TOTAL/REQUIRED_TOTAL,"material_ready_rate_pct6":pct6(D(SUBMITTED_TOTAL)/D(REQUIRED_TOTAL)),
 "scale_base_deposit_total":float(DEP["scale_base"]),"policy_benefit_total":float(DEP["benefit"]),"policy_adjusted_deposit_total":float(DEP["adjusted"]),
 "risk_surcharge_total":float(DEP["surcharge"]),"deposit_final_total":float(DEP["final"]),"deposit_receivable_total":float(DEP["receivable"]),"deposit_suspended_total":float(DEP["suspended"]),
 "deposit_min":float(min(m["deposit"] for m in MERCHANTS)),"deposit_max":float(max(m["deposit"] for m in MERCHANTS)),"deposit_avg":float(sum((m["deposit"] for m in MERCHANTS),D("0.00"))/len(MERCHANTS)),
 "preferential_valid_merchants":sum(1 for m in MERCHANTS if m["effective_cert"]!="未通过核验"),"preferential_invalid_merchants":sum(1 for m in MERCHANTS if m["effective_cert"]=="未通过核验"),
}

skill_desc="平台招商工作流是「平台招商与商家增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商线索评估、入驻申请受理、资质审核、保证金核定、审批分级到开户付款提交的全链路质量门禁。"
roles="招商专员、招商经理、入驻审核专员、平台运营经理、BD经理、招商总监"
ability_options="入驻资质审核 ||| 保证金核定 ||| 审批结论判定 ||| 审批分级 ||| 提交范围界定 ||| 批次材料编制 [6/6]"

prompt=f"""你是{ENTITY}入驻审核专员。2026-12-15 18:00为泉州/湖州童装产业带集中入驻批次证据冻结时点，需对20家童装产业带商家完成入驻资质审核、差异化保证金核定、审批结论判定、审批分级和批次材料编制，输出《童装产业带集中入驻审批报告.xlsx》，供集中审批、补正通知和开户付款提交使用。

现提供：附件01产业带入驻审批任务书与规则；附件02泉州湖州童装商家申请主档；附件03资质材料与审核证据台账；附件04规模分档与保证金政策台账；附件05审批分级路由与集中SLA矩阵。

请完成：①按六项资质逐户评分：Q1主体资格、Q2产业带证明、Q3品牌授权、Q4产品质检、Q5供应能力、Q6合规信用；Q1/Q4/Q6为关键项，任一低于通过线或总分低于60分即不予准入；②按年产量与员工数双门槛复算规模分档，按Q2是否达到通过线确认有效产业带认证等级，执行“100000元类目基准×规模系数×有效产业带优惠系数+风险附加”的保证金差异化核定；③按风险分计算低/中/高风险，风险分由轻微质量瑕疵、产业带材料不一致、缺失材料、侵权记录和重大处罚构成；④按关键项否决优先、缺件补正优先、低风险高分准予、中风险达到70分可有条件通过的顺序判定审批结论；⑤按不予准入/高风险/龙头/保证金130000元阈值升三级审批，按条件通过、补正复审、B/C级或保证金100000元阈值进入二级审批，其余走一级审批；⑥按一级T+2、二级T+4、三级T+6编制集中SLA队列，输出逐户审批截止日、材料补齐截止日、主责岗位、执行动作和8项批次提交材料清单。

注意：本题是泉州/湖州童装单一产业带集中批次，不是常规月度混合类目批次；必须体现产业带优惠政策与规模分档共同造成的差异化保证金。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20家×6项资质=120项判定必须闭合，规模基准-产业带优惠-优惠后保证金、优惠后+风险附加-核定保证金、准入应收+暂缓-核定保证金三处勾稽差均须为0.00。所有数字须可由附件01~05独立复算。"""

golden=f"""《童装产业带集中入驻审批报告》目标结论
（{ENTITY} · 泉州/湖州童装产业带集中入驻批次 · 证据冻结时点2026-12-15 18:00）

一、总体结论
20家商家完成6项资质共120项判定，资质项通过{ITEM_PASS_TOTAL}项、未通过{ITEM_FAIL_TOTAL}项。审批结论为准予入驻{CNT["准予入驻"]}家、有条件通过{CNT["有条件通过"]}家、补正复审{CNT["补正复审"]}家、不予准入{CNT["不予准入"]}家，占比分别为{RESULT_PCT["准予入驻"]}/{RESULT_PCT["有条件通过"]}/{RESULT_PCT["补正复审"]}/{RESULT_PCT["不予准入"]}，四类合计20家。准予入驻为QZ-01、QZ-03、QZ-05、HZ-01、HZ-03、HZ-05；有条件通过为QZ-02、QZ-06、QZ-10、HZ-02；补正复审为QZ-04、QZ-07、QZ-08、HZ-06、HZ-07、HZ-08；不予准入为QZ-09、HZ-04、HZ-09、HZ-10。

二、资质分级审核
资质等级A级{GRADE_CNT["A"]}家、B级{GRADE_CNT["B"]}家、C级{GRADE_CNT["C"]}家、D级{GRADE_CNT["D"]}家。六项通过数为Q1 {QPASS["Q1"]}、Q2 {QPASS["Q2"]}、Q3 {QPASS["Q3"]}、Q4 {QPASS["Q4"]}、Q5 {QPASS["Q5"]}、Q6 {QPASS["Q6"]}，通过率分别为{QPASS_PCT["Q1"]}/{QPASS_PCT["Q2"]}/{QPASS_PCT["Q3"]}/{QPASS_PCT["Q4"]}/{QPASS_PCT["Q5"]}/{QPASS_PCT["Q6"]}。Q2通过数最低，7家因证明逾期、地址不一致或证据缺失按未通过核验处理。资质总分均值{sum(SCORES)/len(SCORES):.2f}分，最低{min(SCORES)}分、最高{max(SCORES)}分。

三、保证金差异化核定
规模分档为小微{TIER_CNT["小微"]}家、成长{TIER_CNT["成长"]}家、规模{TIER_CNT["规模"]}家、龙头{TIER_CNT["龙头"]}家。规模基准保证金合计{fm(DEP["scale_base"])}元，有效产业带优惠{fm(DEP["benefit"])}元，优惠后保证金{fm(DEP["adjusted"])}元，风险附加{fm(DEP["surcharge"])}元，最终核定{fm(DEP["final"])}元。准予与有条件通过商家的准入应收保证金为{fm(DEP["receivable"])}元，补正与不予准入商家暂缓{fm(DEP["suspended"])}元。单户核定最低{fm(min(m["deposit"] for m in MERCHANTS))}元、最高{fm(max(m["deposit"] for m in MERCHANTS))}元。QZ-01/HD对照中，核心认证龙头为98,000.00元；QZ-05同为龙头但标准认证为119,000.00元；HZ-05为一般备案龙头，核定133,000.00元。

四、审批结论判例
QZ-09总分87分，但质检报告410天导致Q4=12分、低于15分关键线，不予准入；HZ-04总分79分，但证照剩余170天导致Q1=12分，不予准入；HZ-10总分88分，但重大处罚导致Q6=8分，不予准入；HZ-09多项关键项未过且总分45分，不予准入。HZ-06总分93分但缺失材料2项，仍须补正复审；QZ-10总分73分、C级、关键项全过且风险中，判定有条件通过。以上判例说明总分不能抵消关键项否决，资质高分也不能替代批次材料齐套。

五、审批分级与集中SLA
审批分级为一级{ROUTE_CNT["一级审批"]}家、二级{ROUTE_CNT["二级审批"]}家、三级{ROUTE_CNT["三级审批"]}家，占比{ROUTE_PCT["一级审批"]}/{ROUTE_PCT["二级审批"]}/{ROUTE_PCT["三级审批"]}。一级审批T+2截止2026-12-17，二级审批T+4截止2026-12-19，三级审批T+6截止2026-12-21；最晚截止日等于集中硬截止，SLA余量最小0天。三级审批包含4家龙头、4家不予准入及高风险/高额边界商户，须由招商总监审批。

六、批次材料与交付要求
批次提交包每户8项、合计{REQUIRED_TOTAL}项；已交{SUBMITTED_TOTAL}项、缺失{MISSING_TOTAL}项，齐备率{pct6(D(SUBMITTED_TOTAL)/D(REQUIRED_TOTAL))}。交付物须保留逐户资质六项、规模分档、有效认证、优惠金额、风险附加、核定保证金、审批结论、审批分级、SLA截止日、材料缺失索引和边界判例。校验表须闭合20家、120项资质、160项材料、三类审批20家，以及保证金规模基准{fm(DEP["scale_base"])}元、优惠{fm(DEP["benefit"])}元、附加{fm(DEP["surcharge"])}元、核定{fm(DEP["final"])}元三处桥接，所有勾稽差为0.00。"""

steps=[
 "锁定批次与口径：以2026-12-15 18:00冻结证据，确认本批仅覆盖泉州/湖州童装产业带20家商家，规则以附件01~05为准。",
 "逐项资质审核：按Q1~Q6计算得分、通过标记、关键项未过数和资质等级，保留报告天数、证照剩余天数、授权链和合规处罚等边界证据。",
 "复算风险与结论：计算风险分和低/中/高风险，按关键项否决、缺件补正、低风险高分准予、中风险条件通过的顺序得出审批结论。",
 "核定差异化保证金：按年产量和员工数判定规模分档，按Q2复核有效认证等级，计算规模基准、产业带优惠、风险附加和最终保证金。",
 "执行审批分级与SLA：按不予准入、高风险、龙头、保证金阈值、结论和资质等级路由一级/二级/三级审批，生成T+2/T+4/T+6队列。",
 "编制批次提交包：逐户核对8项材料，列出缺失代码、补正动作、提交包编号、主责岗位和执行动作。",
 "完成勾稽闭合：复核20家、120项资质、160项材料、结论/等级/分级/规模分布，以及保证金三处桥接差均为0。",
]

rubrics=[
 ["六项资质逐户评分完整且关键项口径正确","20家均须完成Q1~Q6评分与通过标记，共120项；通过100项、未通过20项；Q1/Q4/Q6必须作为关键项处理","入驻审批是资质门禁，不是简单材料清单核对；逐项得分决定补正、条件通过与否决","附件01资质评分规则、交付物资质逐项审核/批次统计勾稽",f"Q1~Q6通过数为{QPASS['Q1']}/{QPASS['Q2']}/{QPASS['Q3']}/{QPASS['Q4']}/{QPASS['Q5']}/{QPASS['Q6']}；总通过{ITEM_PASS_TOTAL}项，容差±0","允许调整列顺序，但每户六项得分、通过线、关键项标记和证据字段必须可追溯","只给通过/不通过结论、不计算六项分数，或把六项平均后覆盖关键项——资质审核失败"],
 ["资质分级与边界判定正确",f"资质等级A/B/C/D为{GRADE_CNT['A']}/{GRADE_CNT['B']}/{GRADE_CNT['C']}/{GRADE_CNT['D']}；总分均值{sum(SCORES)/len(SCORES):.2f}；QZ-09、HZ-04、HZ-10虽总分较高仍因关键项进入D级","分级反映总体质量，关键项反映不可补救风险，两者不能互相替代","附件01结论判定规则、交付物资质逐项审核/边界判例复核","A≥90、B≥75、C≥60；关键项未过或总分<60为D；边界判例容差±0","允许增加评语，但不得改变分数线、关键项集合和D级否决规则","把总分87/79/88的商户因分数较高判为通过，忽略Q4/Q1/Q6关键线——分级错误"],
 ["审批结论四分类正确",f"准予入驻{CNT['准予入驻']}、有条件通过{CNT['有条件通过']}、补正复审{CNT['补正复审']}、不予准入{CNT['不予准入']}，合计20；商户名单须与交付物一致","结论决定后续开户付款、补正通知和关闭申请，必须互斥且可按规则复算","附件01结论判定规则、交付物资质逐项审核/批次统计勾稽",f"四类占比为{RESULT_PCT['准予入驻']}/{RESULT_PCT['有条件通过']}/{RESULT_PCT['补正复审']}/{RESULT_PCT['不予准入']}；计数容差±0","允许使用同义标签，但必须映射到准入、条件、补正、拒绝四种状态","用资质等级直接替代审批结论，或让同一商户同时出现在补正和准予名单——结论错误"],
 ["规模分档与有效产业带认证复算正确",f"规模分档小微/成长/规模/龙头为{TIER_CNT['小微']}/{TIER_CNT['成长']}/{TIER_CNT['规模']}/{TIER_CNT['龙头']}；有效认证为核心2、标准7、一般4、未通过核验7","产业带优惠不能只看申报等级，必须用Q2复核证明有效性；规模也不能只看产量单一指标","附件02申请主档、附件04政策台账、交付物保证金核定","龙头/规模/成长/小微系数1.40/1.20/1.00/0.80；核心/标准/一般/未通过核验系数0.70/0.85/0.95/1.00","允许用表格或公式表达门槛，但年产量与员工数双门槛和Q2通过线不得改变","直接采用商家申报认证、漏看HZ-08地址不一致或未通过Q2仍给优惠——政策适用错误"],
 ["差异化保证金计算与勾稽正确",f"规模基准{fm(DEP['scale_base'])}元、产业带优惠{fm(DEP['benefit'])}元、优惠后{fm(DEP['adjusted'])}元、风险附加{fm(DEP['surcharge'])}元、核定{fm(DEP['final'])}元；三处桥接差均为0.00","保证金是风险定价结果，必须同时体现产业带优惠、规模暴露和风险附加","附件04保证金政策、交付物保证金核定","单户最低85,000.00元、最高133,000.00元；金额容差±0.01，勾稽差容差±0.00","允许增加单户解释，但不得改动基准、系数、附加金额或舍入规则","只按固定档位收取、不使用有效认证系数，或优惠/附加/核定无法闭合——保证金核定失败"],
 ["风险分与审批分级路由正确",f"风险低/中/高为{RISK_CNT['低']}/{RISK_CNT['中']}/{RISK_CNT['高']}；一级/二级/三级审批为{ROUTE_CNT['一级审批']}/{ROUTE_CNT['二级审批']}/{ROUTE_CNT['三级审批']}","风险分连接资质事实、保证金附加和审批层级；分级必须体现不予准入、高风险、龙头与高额保证金升级","附件05审批分级矩阵、交付物审批分级SLA/批次统计勾稽","一级T+2、二级T+4、三级T+6；计数容差±0","允许调整队列排序，但分级触发条件和升级优先级不得改变","把所有商户都交招商总监，或不区分一级/二级/三级——审批分级失败"],
 ["集中审核SLA与执行队列正确","一级2家截止2026-12-17、二级9家截止2026-12-19、三级9家截止2026-12-21；最晚截止日等于硬截止，最小SLA余量0天","集中批次有统一硬截止，SLA队列决定审核资源和升级顺序","附件05集中SLA、交付物审批分级SLA","冻结日2026-12-15；T+2/T+4/T+6；日期容差±0天","允许用自然日队列或工作日说明，但必须与附件规则一致且所有商户有截止日","按申请接收日各自起算导致批次散乱，或不输出主责岗位/截止日——SLA失败"],
 ["批次材料编制与缺件闭环正确",f"每户8项、应交{REQUIRED_TOTAL}项、已交{SUBMITTED_TOTAL}项、缺失{MISSING_TOTAL}项，齐备率{pct6(D(SUBMITTED_TOTAL)/D(REQUIRED_TOTAL))}；缺失代码须逐户可追溯","批次材料编制决定审批包能否提交，缺失索引决定补正动作","附件03材料缺失索引、附件05提交包目录、交付物提交材料清单","材料闭合139+21=160；HZ-09缺失4项为严重缺件，容差±0","允许调整材料排列，但M1~M8目录、内部表单与商家证据边界必须清楚","只看商家是否交件、不列缺失代码，或把补正商户直接编入正式提交包——材料编制失败"],
 ["统计闭合、精度与OOXML公式证据正确","结论、等级、分级、规模均合计20；资质120项、材料160项闭合；金额Decimal+ROUND_HALF_UP两位，百分比6位小数；交付物公式回读零误差","审计型审批报告必须可复算，公式缓存和勾稽差决定证据可信度","交付物批次统计勾稽/保证金核定/审批分级SLA","三处保证金桥接差0.00；材料、计数闭合差0；百分比格式0.000000%","允许增加校验项，但不得改变分母、精度、互斥分类或删除公式缓存","手工填结果无公式、百分比只留2位、类别重叠或桥接差非零——统计证据失败"],
 ["产业带集中批次治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先督办7家未通过核验商家的产业带证明、对9家三级审批商户预排招商总监产能、或对21项缺失材料按M2/M3高发原因复盘园区辅导","加分项考察把审批底稿转化为产业带招商治理、批次排期和商家辅导动作的能力","交付物审批结论总览、保证金核定、提交材料清单、边界判例复核","建议必须引用具体商户、数量、金额、SLA或材料代码，不得为空泛表述","允许等价洞察，如比较泉州与湖州证据质量或复盘优惠政策激励效果","只复述结论、无数据支撑，或建议绕过关键项否决/补正规则直接准入——不构成加分"],
]

spec={
 "tid":TID,"s2":"平台招商工作流","s3":"提交商家入驻审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年平台招商、商家入驻审核与产业带批量招商运营经验，主导过童装产业带集中入驻批次审批；熟悉资质六项评分、关键项否决、规模分档、产业带优惠保证金核定、风险附加、审批分级路由、集中审核SLA与批次材料编制；能够把商家证据台账转化为可审计、可复算、可执行的入驻审批提交包。",
 "prompt":prompt,
 "attach_list":"附件01_产业带入驻审批任务书与规则.xlsx；附件02_泉州湖州童装商家申请主档.xlsx；附件03_资质材料与审核证据台账.xlsx；附件04_规模分档与保证金政策台账.xlsx；附件05_审批分级路由与集中SLA矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为产业带集中入驻审批不是单表材料核对。附件01固化六项资质评分、关键项否决、结论分支和风险评分；附件02提供20家泉州/湖州童装商家的申请主档、年产量和员工数；附件03提供证照、产业带证明、授权、质检、供应能力、合规信用和缺失材料证据；附件04提供规模系数、产业带优惠系数、风险附加和保证金勾稽口径；附件05提供审批分级触发条件、主责岗位、集中SLA和8项提交包目录。缺任一附件，资质分级、有效认证、差异化保证金、审批路由或批次材料闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"童装产业带集中入驻审批报告.xlsx（deliverables/，8个工作表：审批结论总览/资质逐项审核/保证金核定/审批分级SLA/批次统计勾稽/提交材料清单/边界判例复核/审核说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出冻结时点、结论、分级、保证金和材料核心数字；资质逐项审核保留20家×6项评分、关键项、等级、风险和结论；保证金核定桥接规模基准、产业带优惠、风险附加、核定与应收；审批分级SLA给出路由、截止日、岗位和动作；统计表闭合结论、等级、分级、规模、资质项、材料和金额；材料清单逐户列出M1~M8缺失与补正动作；边界判例复核解释高分否决、优惠失效和C级条件通过；说明表保存规则与源数据快照。该底稿是集中审批、补正通知和开户付款提交的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"入驻审核专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="入驻资质审核 \\|\\|\\| 保证金核定 \\|\\|\\| 审批结论判定 \\|\\|\\| 审批分级 \\|\\|\\| 提交范围界定 \\|\\|\\| 批次材料编制 [6/6]"
task_md=f'''---
title: 提交商家入驻审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交商家入驻审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 提交商家入驻审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年12月泉州/湖州童装产业带集中入驻批次。证据冻结时点为2026-12-15 18:00，对象是20家童装产业带商家。任务链路为六项资质审核→规模分档→产业带优惠与风险附加保证金核定→审批结论判定→审批分级路由→集中SLA队列→批次材料编制。

## 与同波 T3 区隔

- T3是**常规月度入驻审批批次**：混合类目、标准保证金档位、常规资质审核。
- 本题是**泉州/湖州童装单一产业带集中批次**：产业带优惠政策+规模分档共同决定差异化保证金，并执行集中审核SLA。
- 本题不使用T3的标准保证金档位判例，也不把材料路由视角混入资质保证金视角。
- 本题只完成入驻审批提交包，不执行开店、商品上架或货款结算。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二A契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 商家：20家；资质：6项/家；判定项：120项，通过{ITEM_PASS_TOTAL}项、未通过{ITEM_FAIL_TOTAL}项。
- 审批结论：准予{CNT["准予入驻"]}、有条件{CNT["有条件通过"]}、补正{CNT["补正复审"]}、不予准入{CNT["不予准入"]}，合计{sum(CNT.values())}。
- 资质等级：A {GRADE_CNT["A"]}、B {GRADE_CNT["B"]}、C {GRADE_CNT["C"]}、D {GRADE_CNT["D"]}。
- 审批分级：一级{ROUTE_CNT["一级审批"]}、二级{ROUTE_CNT["二级审批"]}、三级{ROUTE_CNT["三级审批"]}。
- 规模分档：小微{TIER_CNT["小微"]}、成长{TIER_CNT["成长"]}、规模{TIER_CNT["规模"]}、龙头{TIER_CNT["龙头"]}。
- 保证金：规模基准{fm(DEP["scale_base"])}元，优惠{fm(DEP["benefit"])}元，附加{fm(DEP["surcharge"])}元，核定{fm(DEP["final"])}元，准入应收{fm(DEP["receivable"])}元。
- 材料：应交{REQUIRED_TOTAL}项、已交{SUBMITTED_TOTAL}项、缺失{MISSING_TOTAL}项，齐备率{pct6(D(SUBMITTED_TOTAL)/D(REQUIRED_TOTAL))}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_产业带入驻审批任务书与规则.xlsx、附件02_泉州湖州童装商家申请主档.xlsx、附件03_资质材料与审核证据台账.xlsx、附件04_规模分档与保证金政策台账.xlsx、附件05_审批分级路由与集中SLA矩阵.xlsx
- `deliverables/`（1）：童装产业带集中入驻审批报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交商家入驻审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交商家入驻审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 提交商家入驻审批 |
| 场景 | 泉州/湖州童装产业带集中入驻批次：资质分级审核+差异化保证金+审批结论+审批分级+集中SLA |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：入驻资质审核、保证金核定、审批结论判定、审批分级、提交范围界定、批次材料编制。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 证据冻结：2026-12-15 18:00；集中审批硬截止：2026-12-21；材料编制截止：2026-12-16。
- 对象：泉州/湖州童装产业带20家商家，20×6=120项资质判定。
- 资质：Q1/Q4/Q6为关键项；关键项未过或总分<60直接不予准入。
- 保证金：100000元类目基准×规模系数×有效产业带优惠系数+风险附加。
- 分级：不予准入/高风险/龙头/保证金≥130000元升三级；条件、补正、B/C级或保证金≥100000元为二级；其余一级。
- SLA：一级T+2、二级T+4、三级T+6。

## 与同波题目的实质区隔

T3为常规月度混合类目入驻批次，采用标准保证金档位与常规审核节奏。本题为泉州/湖州童装单一产业带集中批次，核心是产业带优惠政策与规模分档共同驱动差异化保证金，并要求集中审核SLA、批次材料索引和审批分级路由闭合。T4采用材料完整度与权限路由视角，本题不混用该视角判例。

## 关键数字（stats.json实算）

- 结论：准予{CNT["准予入驻"]}、有条件{CNT["有条件通过"]}、补正{CNT["补正复审"]}、不予准入{CNT["不予准入"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：准予={ids_text["准予入驻"]}；有条件={ids_text["有条件通过"]}；补正={ids_text["补正复审"]}；不予准入={ids_text["不予准入"]}。
- 资质：通过{ITEM_PASS_TOTAL}、未通过{ITEM_FAIL_TOTAL}，合计{len(MERCHANTS)*6}；Q1~Q6通过数为{QPASS["Q1"]}/{QPASS["Q2"]}/{QPASS["Q3"]}/{QPASS["Q4"]}/{QPASS["Q5"]}/{QPASS["Q6"]}。
- 等级：A{GRADE_CNT["A"]}、B{GRADE_CNT["B"]}、C{GRADE_CNT["C"]}、D{GRADE_CNT["D"]}；总分均值{sum(SCORES)/len(SCORES):.2f}，最低{min(SCORES)}、最高{max(SCORES)}。
- 分级：一级{ROUTE_CNT["一级审批"]}、二级{ROUTE_CNT["二级审批"]}、三级{ROUTE_CNT["三级审批"]}；最晚审批截止2026-12-21，最小SLA余量0天。
- 保证金：规模基准{fm(DEP["scale_base"])}元、优惠{fm(DEP["benefit"])}元、优惠后{fm(DEP["adjusted"])}元、风险附加{fm(DEP["surcharge"])}元、核定{fm(DEP["final"])}元；应收{fm(DEP["receivable"])}元、暂缓{fm(DEP["suspended"])}元。
- 材料：应交{REQUIRED_TOTAL}项、已交{SUBMITTED_TOTAL}项、缺失{MISSING_TOTAL}项，齐备率{pct6(D(SUBMITTED_TOTAL)/D(REQUIRED_TOTAL))}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_产业带入驻审批任务书与规则.xlsx、附件02_泉州湖州童装商家申请主档.xlsx、附件03_资质材料与审核证据台账.xlsx、附件04_规模分档与保证金政策台账.xlsx、附件05_审批分级路由与集中SLA矩阵.xlsx
- deliverables/：童装产业带集中入驻审批报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"batch_close":BATCH_CLOSE.isoformat(),"material_compile_due":MATERIAL_COMPILE_DUE.isoformat(),"batch_code":BATCH_CODE,
 "base_deposit":float(BASE_DEPOSIT),"scale_coefficients":{k:float(v) for k,v in SCALE_COEFF.items()},"belt_coefficients":{k:float(v) for k,v in BELT_COEFF.items()},"risk_surcharge_rules":{k:float(v) for k,v in RISK_SURCHARGE.items()},
 "sla_days":SLA_ROUTE,"merchant_summary":{m["id"]:dict(company=m["company"],city=m["city"],subcat=m["subcat"],tier=m["tier"],score=m["score"],grade=m["grade"],risk_score=m["risk_score"],risk=m["risk"],conclusion=m["conclusion"],effective_cert=m["effective_cert"],scale_base=float(m["scale_base"]),policy_benefit=float(m["policy_benefit"]),risk_surcharge=float(m["risk_surcharge"]),deposit=float(m["deposit"]),receivable=float(m["receivable"]),route=m["route"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat(),missing_docs=m["missing_docs"],missing_codes=m["missing_codes"],failed_items=m["failed_items"],reason=m["reason"]) for m in MERCHANTS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","conclusions":stats["conclusion_counts"],"deposit_final_total":stats["deposit_final_total"],"deposit_receivable_total":stats["deposit_receivable_total"],"material_ready_rate":stats["material_ready_rate"]},ensure_ascii=False))
