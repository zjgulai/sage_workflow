#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037531724123958 大促前集中入驻审批提交包。"""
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

TID = "7709037531724123958"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 10, 20)
SUBMISSION_DEADLINE = date(2026, 10, 24)
CAMPAIGN_START = date(2026, 10, 31)
URGENT_DAYS = 7
LARGE_SKU = 150
MAJOR_STORES = 3
MAJOR_CAPITAL = Decimal("5000.00")  # 万元
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# id, 店铺, 类目, 品牌模式, 申请日, 计划上线日, 大促参与, 计划门店数,
# 注册资本万元, 首批SKU, 跨境进口, 战略KA, 合规异常, 加急授权, 指定提交角色, 提交人
MERCHANT_ROWS = [
 ("A-01","小棉被婴童用品店","婴童用品","自有品牌","2026-10-10","2026-11-08","是",1,"1000.00",80,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-02","初乳时光食品专营店","婴童食品","代理品牌","2026-10-08","2026-10-26","是",1,"1800.00",110,"否","否","否","否","招商经理","林蔚"),
 ("A-03","星贝玩具旗舰店","玩具教具","自有品牌","2026-10-06","2026-11-03","是",1,"2200.00",95,"否","否","否","是","入驻审核专员","赵棠"),
 ("A-04","蓝湾KA母婴旗舰店","婴童用品","自有品牌","2026-09-29","2026-11-01","是",2,"4500.00",130,"否","是","否","否","招商总监","周谨"),
 ("A-05","海澄进口母婴店","婴童食品","代理品牌","2026-10-02","2026-11-05","否",1,"2600.00",90,"是","否","否","否","招商经理","林蔚"),
 ("A-06","麦芽亲子用品店","婴童用品","自有品牌","2026-10-09","2026-11-09","是",1,"900.00",70,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-07","棉柔宝贝童装店","童装童鞋","经销品牌","2026-10-05","2026-10-25","是",1,"1200.00",100,"否","否","否","否","招商经理","林蔚"),
 ("A-08","安哺多店母婴馆","婴童用品","自有品牌","2026-09-30","2026-11-06","是",3,"3000.00",118,"否","否","否","否","招商总监","周谨"),
 ("A-09","青禾孕妈用品店","孕妈用品","自有品牌","2026-10-12","2026-11-10","否",1,"700.00",60,"否","否","否","否","品类运营","许乔"),
 ("A-10","优乳世家食品店","婴童食品","自有品牌","2026-10-07","2026-11-08","否",1,"1500.00",85,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-11","小鹿玩具专营店","玩具教具","经销品牌","2026-10-03","2026-11-02","是",1,"2000.00",165,"否","否","否","否","平台运营经理","沈岚"),
 ("A-12","恒贝母婴集团店","婴童用品","自有品牌","2026-09-30","2026-11-06","是",2,"6500.00",140,"否","否","否","否","招商总监","周谨"),
 ("A-13","珊瑚童装店","童装童鞋","自有品牌","2026-10-11","2026-11-09","否",1,"800.00",65,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-14","童语优选专营店","婴童用品","代理品牌","2026-10-04","2026-10-24","是",1,"1600.00",120,"否","否","否","否","招商经理","林蔚"),
 ("A-15","云朵喂养用品店","婴童用品","经销品牌","2026-09-28","2026-11-04","是",1,"2100.00",105,"否","否","是","否","招商总监","周谨"),
 ("A-16","木棉宝贝用品店","婴童用品","自有品牌","2026-10-10","2026-11-11","否",2,"950.00",75,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-17","柚子玩具店","玩具教具","自有品牌","2026-10-06","2026-11-02","是",1,"1300.00",98,"否","否","否","是","入驻审核专员","赵棠"),
 ("A-18","布谷孕妈用品店","孕妈用品","自有品牌","2026-10-13","2026-11-12","否",1,"650.00",55,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-19","贝恩国际母婴店","婴童食品","代理品牌","2026-09-27","2026-10-30","是",1,"2800.00",125,"否","是","否","否","招商经理","林蔚"),
 ("A-20","暖树亲子店","童装童鞋","经销品牌","2026-10-08","2026-10-23","是",1,"1100.00",92,"否","否","否","否","招商经理","林蔚"),
 ("A-21","栗子童趣店","玩具教具","代理品牌","2026-10-12","2026-11-07","否",1,"1000.00",88,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-22","悦洋进口食品店","婴童食品","代理品牌","2026-10-01","2026-11-03","是",1,"2300.00",100,"是","否","否","否","招商总监","周谨"),
 ("A-23","禾苗亲子用品店","婴童用品","自有品牌","2026-10-14","2026-11-13","否",1,"720.00",62,"否","否","否","否","入驻审核专员","赵棠"),
 ("A-24","甜橙童装店","童装童鞋","经销品牌","2026-10-09","2026-10-27","是",2,"1400.00",108,"否","否","否","否","招商经理","林蔚"),
]

MATERIALS = [
 ("M01","营业执照","关键","全部商家"),
 ("M02","法人身份证明","关键","全部商家"),
 ("M03","类目许可证","关键","婴童食品、玩具教具"),
 ("M04","品牌授权链","关键","代理品牌、经销品牌"),
 ("M05","质检报告","关键","全部商家"),
 ("M06","结算账户证明","关键","全部商家"),
 ("M07","大促服务承诺书","辅助","参加双11大促"),
 ("M08","仓储物流方案","辅助","参加双11大促或计划门店数≥2"),
 ("M09","跨境进口证明","关键","跨境进口商家"),
]
MATERIAL_NAME = {x[0]:x[1] for x in MATERIALS}
MATERIAL_CRIT = {x[0]:x[2] for x in MATERIALS}

# 手工设置的缺口判例；未列出的适用材料均为有效。
ISSUE_MAP = {
 ("A-06","M05"):"缺失", ("A-06","M07"):"缺失",
 ("A-07","M07"):"缺失",
 ("A-10","M03"):"过期",
 ("A-14","M04"):"信息不一致",
 ("A-16","M08"):"缺失",
 ("A-19","M03"):"缺失", ("A-19","M05"):"过期",
 ("A-21","M02"):"信息不一致", ("A-21","M06"):"缺失",
 ("A-24","M07"):"缺失", ("A-24","M08"):"过期",
}

ROUTE_ORDER = ["普通路由", "加急路由", "重大路由"]
DECISION_ORDER = ["纳入提交包", "退回补件", "移交重派"]
PERMISSION_ORDER = ["权限通过", "权限不足"]
MATERIAL_RESULT_ORDER = ["材料完整", "材料补正"]
CATEGORY_ORDER = ["婴童食品", "婴童用品", "童装童鞋", "玩具教具", "孕妈用品"]
ROUTE_SLA = {"普通路由":3, "加急路由":1, "重大路由":5}
ROLE_SCOPE = {
 "入驻审核专员":{"普通路由"},
 "品类运营":set(),
 "招商经理":{"普通路由","加急路由"},
 "平台运营经理":{"普通路由","加急路由"},
 "招商总监":{"普通路由","加急路由","重大路由"},
}
MIN_SUBMIT_ROLE = {"普通路由":"入驻审核专员", "加急路由":"招商经理", "重大路由":"招商总监"}
FINAL_APPROVER = {"普通路由":"招商经理", "加急路由":"平台运营经理", "重大路由":"招商总监"}


def applicable(material_code, m):
    if material_code in ("M01","M02","M05","M06"):
        return True
    if material_code == "M03":
        return m["category"] in ("婴童食品","玩具教具")
    if material_code == "M04":
        return m["brand_model"] in ("代理品牌","经销品牌")
    if material_code == "M07":
        return m["promo"] == "是"
    if material_code == "M08":
        return m["promo"] == "是" or m["planned_stores"] >= 2
    if material_code == "M09":
        return m["cross_border"] == "是"
    raise ValueError(material_code)


MERCHANTS = {}
for row in MERCHANT_ROWS:
    (mid,shop,category,brand_model,app_day,launch_day,promo,stores,capital,sku,
     cross,strategic,exception,urgent_auth,role,operator) = row
    app_date, launch_date = dt(app_day), dt(launch_day)
    days_to_launch = (launch_date - FREEZE).days
    major_flags = {
        "战略KA": strategic == "是",
        "合规异常": exception == "是",
        "进口婴童食品": cross == "是" and category == "婴童食品",
        "多店经营": stores >= MAJOR_STORES,
        "高注册资本": money(capital) >= MAJOR_CAPITAL,
    }
    urgent_flags = {
        "大促7天内上线": promo == "是" and days_to_launch <= URGENT_DAYS,
        "加急授权": urgent_auth == "是",
        "首批SKU达到150": sku >= LARGE_SKU,
    }
    major_trigger_count = sum(1 for x in major_flags.values() if x)
    urgent_trigger_count = sum(1 for x in urgent_flags.values() if x)
    route = "重大路由" if major_trigger_count else "加急路由" if urgent_trigger_count else "普通路由"
    permission = "权限通过" if route in ROLE_SCOPE[role] else "权限不足"
    m = dict(id=mid,shop=shop,category=category,brand_model=brand_model,
             app_date=app_date,launch_date=launch_date,days_to_launch=days_to_launch,
             promo=promo,planned_stores=stores,capital=money(capital),sku=sku,
             cross_border=cross,strategic=strategic,compliance_exception=exception,
             urgent_auth=urgent_auth,assigned_role=role,operator=operator,
             major_flags=major_flags,urgent_flags=urgent_flags,
             major_trigger_count=major_trigger_count,urgent_trigger_count=urgent_trigger_count,
             route=route,permission_result=permission,
             min_submit_role=MIN_SUBMIT_ROLE[route],final_approver=FINAL_APPROVER[route])
    m["major_reason"] = next((k for k,v in major_flags.items() if v), "无")
    m["urgent_reason"] = next((k for k,v in urgent_flags.items() if v), "无")
    MERCHANTS[mid] = m

MATERIAL_ROWS = []
for m in MERCHANTS.values():
    for code,name,criticality,rule in MATERIALS:
        is_applicable = applicable(code,m)
        status = ISSUE_MAP.get((m["id"],code),"有效") if is_applicable else "不适用"
        version_date = date(2026,10,15) if status in ("有效","过期","信息不一致") else None
        MATERIAL_ROWS.append(dict(item_id=f'{m["id"]}-{code}',merchant=m["id"],code=code,name=name,
                                  criticality=criticality,rule=rule,applicable=is_applicable,
                                  applicable_text="是" if is_applicable else "否",status=status,
                                  version_date=version_date))

for m in MERCHANTS.values():
    rows = [r for r in MATERIAL_ROWS if r["merchant"] == m["id"]]
    req = [r for r in rows if r["applicable"]]
    valid = [r for r in req if r["status"] == "有效"]
    invalid = [r for r in req if r["status"] != "有效"]
    critical_invalid = [r for r in invalid if r["criticality"] == "关键"]
    aux_invalid = [r for r in invalid if r["criticality"] == "辅助"]
    m["required_count"] = len(req)
    m["valid_count"] = len(valid)
    m["invalid_count"] = len(invalid)
    m["critical_invalid_count"] = len(critical_invalid)
    m["aux_invalid_count"] = len(aux_invalid)
    m["missing_count"] = sum(1 for r in invalid if r["status"] == "缺失")
    m["expired_count"] = sum(1 for r in invalid if r["status"] == "过期")
    m["mismatch_count"] = sum(1 for r in invalid if r["status"] == "信息不一致")
    m["completion_rate"] = len(valid) / len(req)
    m["material_result"] = "材料完整" if not invalid else "材料补正"
    m["primary_gap"] = "关键材料缺口" if critical_invalid else "辅助材料缺口" if aux_invalid else "无"
    m["issue_summary"] = "；".join(f'{r["code"]}{r["name"]}{r["status"]}' for r in invalid) or "无"
    if m["material_result"] == "材料补正":
        decision = "退回补件"
    elif m["permission_result"] == "权限不足":
        decision = "移交重派"
    else:
        decision = "纳入提交包"
    m["submission_decision"] = decision
    if decision == "纳入提交包":
        m["package_type"] = m["route"].replace("路由","提交包")
        m["action"] = "按层级路由提交审批包，并同步材料、路由因子与权限校验页"
        m["owner"] = FINAL_APPROVER[m["route"]]
        m["sla_days"] = ROUTE_SLA[m["route"]]
    elif decision == "退回补件":
        m["package_type"] = "材料补件包"
        m["action"] = "生成补件清单并退回商家，补齐后重新进入层级路由"
        m["owner"] = "入驻审核专员"
        m["sla_days"] = 2
    else:
        m["package_type"] = "权限重派单"
        m["action"] = f'移交{MIN_SUBMIT_ROLE[m["route"]]}或更高授权角色重新提交'
        m["owner"] = "平台运营经理"
        m["sla_days"] = 1
    m["due_date"] = FREEZE + timedelta(days=m["sla_days"])

MVALUES = list(MERCHANTS.values())
TOTAL_MERCHANTS = len(MVALUES)
TOTAL_MATERIAL_ROWS = len(MATERIAL_ROWS)
ROUTE_CNT = Counter(m["route"] for m in MVALUES)
DECISION_CNT = Counter(m["submission_decision"] for m in MVALUES)
PERMISSION_CNT = Counter(m["permission_result"] for m in MVALUES)
MATERIAL_RESULT_CNT = Counter(m["material_result"] for m in MVALUES)
CATEGORY_CNT = Counter(m["category"] for m in MVALUES)
REQUIRED_TOTAL = sum(m["required_count"] for m in MVALUES)
VALID_TOTAL = sum(m["valid_count"] for m in MVALUES)
INVALID_TOTAL = sum(m["invalid_count"] for m in MVALUES)
CRITICAL_INVALID_TOTAL = sum(m["critical_invalid_count"] for m in MVALUES)
AUX_INVALID_TOTAL = sum(m["aux_invalid_count"] for m in MVALUES)
NOT_APPLICABLE_TOTAL = TOTAL_MATERIAL_ROWS - REQUIRED_TOTAL
MISSING_TOTAL = sum(m["missing_count"] for m in MVALUES)
EXPIRED_TOTAL = sum(m["expired_count"] for m in MVALUES)
MISMATCH_TOTAL = sum(m["mismatch_count"] for m in MVALUES)
CAPITAL_TOTAL = money(sum((m["capital"] for m in MVALUES), Decimal("0.00")))
CAPITAL_BY_ROUTE = {r:money(sum((m["capital"] for m in MVALUES if m["route"] == r), Decimal("0.00"))) for r in ROUTE_ORDER}
CAPITAL_BY_CATEGORY = {c:money(sum((m["capital"] for m in MVALUES if m["category"] == c), Decimal("0.00"))) for c in CATEGORY_ORDER}
SUBMITTED_ROUTE_CNT = {r:sum(1 for m in MVALUES if m["route"] == r and m["submission_decision"] == "纳入提交包") for r in ROUTE_ORDER}
SUBMITTED_TOTAL = sum(SUBMITTED_ROUTE_CNT.values())
HIGH_ROUTE_TOTAL = ROUTE_CNT["加急路由"] + ROUTE_CNT["重大路由"]
MAJOR_TRIGGER_CNT = {k:sum(1 for m in MVALUES if m["major_flags"][k]) for k in ["战略KA","合规异常","进口婴童食品","多店经营","高注册资本"]}
URGENT_TRIGGER_CNT = {k:sum(1 for m in MVALUES if not m["major_trigger_count"] and m["urgent_flags"][k]) for k in ["大促7天内上线","加急授权","首批SKU达到150"]}
ISSUE_STATUS_CNT = Counter(r["status"] for r in MATERIAL_ROWS if r["applicable"] and r["status"] != "有效")
ISSUE_MATERIAL_CNT = Counter(r["code"] for r in MATERIAL_ROWS if r["applicable"] and r["status"] != "有效")
COMPLETE_RATE_TOTAL = VALID_TOTAL / REQUIRED_TOTAL
HIGH_ROUTE_RATE = HIGH_ROUTE_TOTAL / TOTAL_MERCHANTS
PACKAGE_TYPE_CNT = Counter(m["package_type"] for m in MVALUES)

# 计数闭合与场景覆盖断言：聚合值均由源数据实算，不把结果数字写成常量。
assert TOTAL_MATERIAL_ROWS == TOTAL_MERCHANTS * len(MATERIALS)
assert REQUIRED_TOTAL + NOT_APPLICABLE_TOTAL == TOTAL_MATERIAL_ROWS
assert VALID_TOTAL + INVALID_TOTAL == REQUIRED_TOTAL
assert CRITICAL_INVALID_TOTAL + AUX_INVALID_TOTAL == INVALID_TOTAL
assert MISSING_TOTAL + EXPIRED_TOTAL + MISMATCH_TOTAL == INVALID_TOTAL
assert sum(ROUTE_CNT.values()) == TOTAL_MERCHANTS
assert sum(DECISION_CNT.values()) == TOTAL_MERCHANTS
assert sum(PERMISSION_CNT.values()) == TOTAL_MERCHANTS
assert sum(MATERIAL_RESULT_CNT.values()) == TOTAL_MERCHANTS
assert sum(CAPITAL_BY_ROUTE.values()) == CAPITAL_TOTAL
assert sum(CAPITAL_BY_CATEGORY.values()) == CAPITAL_TOTAL
assert SUBMITTED_TOTAL == DECISION_CNT["纳入提交包"]
assert all(ROUTE_CNT[r] > 0 for r in ROUTE_ORDER)
assert all(DECISION_CNT[x] > 0 for x in DECISION_ORDER)
assert all(PERMISSION_CNT[x] > 0 for x in PERMISSION_ORDER)
assert all(MATERIAL_RESULT_CNT[x] > 0 for x in MATERIAL_RESULT_ORDER)
assert all(sum(1 for m in MVALUES if m["route"] == r and m["submission_decision"] == "纳入提交包") > 0 for r in ROUTE_ORDER)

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
sheet_table(wb,"审批任务书",f"{ENTITY} · 双11前集中入驻审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","双11前集中入驻审批批次"],["冻结时点","2026-10-20 18:00"],["提交截止","2026-10-24 18:00"],["大促首轮开始","2026-10-31"],
 ["对象","入驻申请单、材料明细、路由因子与提交分工"],["输出","大促前集中入驻审批提交包.xlsx"],["边界","本题做材料完整度、层级路由、权限矩阵与提交包输出，不做资质保证金核定"]],[24,112])
sheet_table(wb,"材料规则",f"{ENTITY} · 入驻材料完整度规则",["材料代码","材料名称","关键性","适用规则","有效口径"],[
 [code,name,crit,rule,"状态为有效；缺失、过期、信息不一致均为无效"] for code,name,crit,rule in MATERIALS],[12,22,12,44,72])
sheet_table(wb,"层级路由规则",f"{ENTITY} · 普通/加急/重大三级路由",["层级","触发条件","优先级","提交SLA"],[
 ["重大路由","战略KA、合规异常、进口婴童食品、计划门店数≥3、注册资本≥5000万元，任一命中",1,"5个工作日"],
 ["加急授权路由","未命中重大；大促参与且距计划上线≤7天、已取得加急授权、首批SKU≥150，任一命中",2,"1个工作日"],
 ["普通路由","未命中重大和加急",3,"3个工作日"],
 ["判定顺序","重大优先于加急，加急优先于普通；触发只决定审批层级，不替代材料核验","规则","按层级执行"]],[18,94,12,18])
sheet_table(wb,"提交口径",f"{ENTITY} · 审批提交包编制口径",["结论","适用条件","输出包","后续动作"],[
 ["纳入提交包","材料完整且指定角色覆盖层级路由权限","普通/加急/重大提交包","提交对应审批链"],
 ["退回补件","任一适用材料缺失、过期或信息不一致","材料补件包","列明材料代码、状态和补齐要求"],
 ["移交重派","材料完整但指定角色不覆盖层级路由权限","权限重派单","移交最低授权角色或更高授权角色"],
 ["统计闭合","商家、路由、权限、结论、材料和注册资本均分项汇总","校验表","所有勾稽差为0"]],[18,68,24,64])
wb.save(os.path.join(ATT,"附件01_入驻审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"入驻申请清单",f"{ENTITY} · 双11前入驻申请清单",["商家ID","店铺名称","类目","品牌模式","申请日期","计划上线日","大促参与","计划门店数","注册资本万元","首批SKU","跨境进口","战略KA","合规异常","加急授权"],
 [[m["id"],m["shop"],m["category"],m["brand_model"],m["app_date"],m["launch_date"],m["promo"],m["planned_stores"],float(m["capital"]),m["sku"],m["cross_border"],m["strategic"],m["compliance_exception"],m["urgent_auth"]] for m in MVALUES],
 [12,24,14,14,14,14,12,12,14,10,10,10,10,10],{5:"yyyy-mm-dd",6:"yyyy-mm-dd",8:INT,9:NUM2,10:INT},
 ["计划上线日和申请日期为原始申请字段；是否触发路由须结合附件01规则复算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 入驻申请字段口径",["字段","说明"],[
 ["品牌模式","自有品牌无需品牌授权链；代理品牌和经销品牌须提供授权链"],["大促参与","为‘是’时须提供大促服务承诺书，并可能触发加急路由"],["注册资本万元","仅作为重大路由触发因子，不做保证金核定"],["合规异常","存在未结案合规异常时直接进入重大路由"],["加急授权","平台招商负责人书面授权的加急证据"]],[22,104])
wb.save(os.path.join(ATT,"附件02_大促入驻申请清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"材料明细",f"{ENTITY} · 入驻材料逐项明细",["明细ID","商家ID","材料代码","材料名称","关键性","适用","状态","版本日期"],
 [[r["item_id"],r["merchant"],r["code"],r["name"],r["criticality"],r["applicable_text"],r["status"],r["version_date"] or ""] for r in MATERIAL_ROWS],
 [16,12,10,20,10,10,12,14],{8:"yyyy-mm-dd"},
 ["状态只允许有效、缺失、过期、信息不一致、不适用；不适用行不计入应提供材料。"])
sheet_table(wb,"材料状态口径",f"{ENTITY} · 材料状态口径",["状态","判定含义","处理要求"],[
 ["有效","材料在有效期内且主体、类目、授权链信息一致","可进入完整度结论"],["缺失","应提供但未收到有效文件","列入补件清单"],["过期","文件存在但有效期或版本失效","列入补件清单"],["信息不一致","主体、品牌、类目或账户信息不能互相印证","列入补件清单"],["不适用","按规则无需提供","不计入应提供基数"]],[16,72,56])
wb.save(os.path.join(ATT,"附件03_材料完整度明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"路由因子台账",f"{ENTITY} · 入驻审批层级路由因子台账",["商家ID","距计划上线天数","大促参与","计划门店数","注册资本万元","首批SKU","跨境进口","战略KA","合规异常","加急授权","进口婴童食品因子","多店经营因子","高注册资本因子"],
 [[m["id"],m["days_to_launch"],m["promo"],m["planned_stores"],float(m["capital"]),m["sku"],m["cross_border"],m["strategic"],m["compliance_exception"],m["urgent_auth"],"是" if m["major_flags"]["进口婴童食品"] else "否","是" if m["major_flags"]["多店经营"] else "否","是" if m["major_flags"]["高注册资本"] else "否"] for m in MVALUES],
 [12,16,10,12,14,10,10,10,10,10,16,14,16],{2:INT,4:INT,5:NUM2,6:INT},
 ["本表只列因子事实，不列最终层级；最终层级须按附件01优先级复算。"])
sheet_table(wb,"触发因子定义",f"{ENTITY} · 路由触发因子定义",["因子","类型","定义"],[
 ["战略KA","重大","平台招商委员会认定的关键商家"],["合规异常","重大","存在未结案合规异常或专项调查"],["进口婴童食品","重大","跨境进口且类目为婴童食品"],["多店经营","重大","计划门店数≥3"],["高注册资本","重大","注册资本≥5000万元"],["大促7天内上线","加急","参加双11且距计划上线≤7天"],["加急授权","加急","已有书面加急授权"],["首批SKU达到150","加急","首批SKU≥150"]],[20,12,86])
wb.save(os.path.join(ATT,"附件04_层级路由因子台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"权限矩阵",f"{ENTITY} · 入驻审批提交权限矩阵",["角色","普通路由","加急路由","重大路由","边界说明"],[
 ["入驻审核专员","可提交","不可提交","不可提交","只能提交普通路由；不得越级提交加急或重大"],
 ["品类运营","不可提交","不可提交","不可提交","可做类目意见，不具备审批提交权限"],
 ["招商经理","可提交","可提交","不可提交","不得提交重大路由"],
 ["平台运营经理","可提交","可提交","不可提交","不得提交重大路由"],
 ["招商总监","可提交","可提交","可提交","覆盖全部层级"]],[18,14,14,14,72])
sheet_table(wb,"审批链与SLA",f"{ENTITY} · 层级审批链与SLA",["层级","最低提交角色","最终审批角色","提交SLA","审批链"],[
 ["普通路由","入驻审核专员","招商经理","3个工作日","材料复核→类目确认→招商经理审批"],
 ["加急路由","招商经理","平台运营经理","1个工作日","材料复核→招商经理复核→平台运营经理审批"],
 ["重大路由","招商总监","招商总监","5个工作日","材料复核→合规会签→招商总监审批"]],[16,20,20,14,72])
sheet_table(wb,"提交分工",f"{ENTITY} · 商家提交分工台账",["商家ID","提交人","指定提交角色","原定协助岗位"],
 [[m["id"],m["operator"],m["assigned_role"],"品类运营"] for m in MVALUES],[12,14,20,20],None,
 ["指定提交角色是权限核验输入；是否通过须结合权限矩阵和层级路由复算。"])
wb.save(os.path.join(ATT,"附件05_权限矩阵与审批分工.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="提交结论总览"
ws.cell(1,1,f"{ENTITY} · 双11前集中入驻审批提交包").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"冻结日",FREEZE,"yyyy-mm-dd"),(4,"提交截止日",SUBMISSION_DEADLINE,"yyyy-mm-dd"),(5,"大促首轮开始",CAMPAIGN_START,"yyyy-mm-dd"),
 (6,"加急上线阈值天数",URGENT_DAYS,INT),(7,"首批SKU加急阈值",LARGE_SKU,INT),(8,"重大注册资本阈值万元",float(MAJOR_CAPITAL),NUM2),(9,"重大门店数阈值",MAJOR_STORES,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["入驻申请数",("=COUNTA('商家逐项判定'!A4:A27)",TOTAL_MERCHANTS),"附件02逐户清单"],
 ["材料明细行",("=B12*9",TOTAL_MATERIAL_ROWS),"24家×9类材料"],
 ["适用材料项",("=SUM('材料完整度复算'!H4:H219)",REQUIRED_TOTAL),"剔除不适用"],
 ["有效材料项",("=SUM('材料完整度复算'!I4:I219)",VALID_TOTAL),"状态=有效"],
 ["无效材料项",("=SUM('材料完整度复算'!J4:J219)",INVALID_TOTAL),"缺失/过期/信息不一致"],
 ["材料完整商家",('=COUNTIF(\'商家逐项判定\'!V4:V27,"材料完整")',MATERIAL_RESULT_CNT["材料完整"]),"全部适用材料有效"],
 ["材料补正商家",('=COUNTIF(\'商家逐项判定\'!V4:V27,"材料补正")',MATERIAL_RESULT_CNT["材料补正"]),"存在任一无效适用材料"],
 ["普通路由",('=COUNTIF(\'商家逐项判定\'!R4:R27,"普通路由")',ROUTE_CNT["普通路由"]),"三级路由之一"],
 ["加急路由",('=COUNTIF(\'商家逐项判定\'!R4:R27,"加急路由")',ROUTE_CNT["加急路由"]),"三级路由之一"],
 ["重大路由",('=COUNTIF(\'商家逐项判定\'!R4:R27,"重大路由")',ROUTE_CNT["重大路由"]),"三级路由之一"],
 ["纳入提交包",('=COUNTIF(\'商家逐项判定\'!Z4:Z27,"纳入提交包")',DECISION_CNT["纳入提交包"]),"材料完整且权限通过"],
 ["退回补件",('=COUNTIF(\'商家逐项判定\'!Z4:Z27,"退回补件")',DECISION_CNT["退回补件"]),"材料补正优先"],
 ["移交重派",('=COUNTIF(\'商家逐项判定\'!Z4:Z27,"移交重派")',DECISION_CNT["移交重派"]),"权限不足且材料完整"],
 ["权限通过",('=COUNTIF(\'商家逐项判定\'!Y4:Y27,"权限通过")',PERMISSION_CNT["权限通过"]),"角色覆盖层级"],
 ["权限不足",('=COUNTIF(\'商家逐项判定\'!Y4:Y27,"权限不足")',PERMISSION_CNT["权限不足"]),"角色不覆盖层级"],
 ["注册资本合计万元",("=SUM('商家逐项判定'!J4:J27)",float(CAPITAL_TOTAL)),"路由桥接口径"],
 ["关键材料缺口项",("=SUM('材料完整度复算'!K4:K219)",CRITICAL_INVALID_TOTAL),"关键性=关键"],
 ["辅助材料缺口项",("=SUM('材料完整度复算'!L4:L219)",AUX_INVALID_TOTAL),"关键性=辅助"],
 ["加急及重大占比",("=(B20+B21)/B12",HIGH_ROUTE_RATE),"高峰审批压力"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1):
        fmt = PCT6 if i==30 and j==2 else NUM2 if i==27 and j==2 else INT if j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[28,32,64]); wrap_all(ws,1)

# Material recalculation sheet
ws=wb.create_sheet("材料完整度复算")
mh=["明细ID","商家ID","材料代码","材料名称","关键性","适用","状态","应提供标记","有效标记","无效标记","关键无效标记","辅助无效标记","问题类型"]
ws.cell(1,1,f"{ENTITY} · 材料完整度逐项复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,r in enumerate(MATERIAL_ROWS,4):
    vals=[r["item_id"],r["merchant"],r["code"],r["name"],r["criticality"],r["applicable_text"],r["status"],
          (f'=IF(F{row}="是",1,0)',1 if r["applicable"] else 0),
          (f'=IF(AND(F{row}="是",G{row}="有效"),1,0)',1 if r["applicable"] and r["status"]=="有效" else 0),
          (f'=IF(AND(F{row}="是",G{row}<>"有效"),1,0)',1 if r["applicable"] and r["status"]!="有效" else 0),
          (f'=IF(AND(J{row}=1,E{row}="关键"),1,0)',1 if r["applicable"] and r["status"]!="有效" and r["criticality"]=="关键" else 0),
          (f'=IF(AND(J{row}=1,E{row}="辅助"),1,0)',1 if r["applicable"] and r["status"]!="有效" and r["criticality"]=="辅助" else 0),
          (f'=IF(J{row}=0,"无",G{row})',r["status"] if r["applicable"] and r["status"]!="有效" else "无")]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (8,9,10,11,12) else None)
put(ws,222,1,"按商家汇总",bold=True); ws.merge_cells("A222:L222")
sh=["商家ID","应提供","有效","无效","关键无效","辅助无效","完整率","材料结论","缺失数","过期数","信息不一致数","首要缺口"]
for j,h in enumerate(sh,1): put(ws,223,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+224
    vals=[m["id"],
      (f'=COUNTIFS($B$4:$B$219,A{row},$F$4:$F$219,"是")',m["required_count"]),
      (f'=COUNTIFS($B$4:$B$219,A{row},$F$4:$F$219,"是",$G$4:$G$219,"有效")',m["valid_count"]),
      (f'=B{row}-C{row}',m["invalid_count"]),
      (f'=SUMIF($B$4:$B$219,A{row},$K$4:$K$219)',m["critical_invalid_count"]),
      (f'=SUMIF($B$4:$B$219,A{row},$L$4:$L$219)',m["aux_invalid_count"]),
      (f'=C{row}/B{row}',m["completion_rate"]),
      (f'=IF(D{row}=0,"材料完整","材料补正")',m["material_result"]),
      (f'=COUNTIFS($B$4:$B$219,A{row},$F$4:$F$219,"是",$G$4:$G$219,"缺失")',m["missing_count"]),
      (f'=COUNTIFS($B$4:$B$219,A{row},$F$4:$F$219,"是",$G$4:$G$219,"过期")',m["expired_count"]),
      (f'=COUNTIFS($B$4:$B$219,A{row},$F$4:$F$219,"是",$G$4:$G$219,"信息不一致")',m["mismatch_count"]),
      (f'=IF(E{row}>0,"关键材料缺口",IF(F{row}>0,"辅助材料缺口","无"))',m["primary_gap"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=PCT6 if j==7 else INT if j in (2,3,4,5,6,9,10,11) else None)
put(ws,251,1,"材料闭合校验",bold=True); ws.merge_cells("A251:F251")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,252,j,h,bold=True,fill=HDR)
mchecks=[
 ("明细行总数","=COUNTA(A4:A219)",TOTAL_MATERIAL_ROWS,"=24*9",TOTAL_MATERIAL_ROWS,"24家×9类材料"),
 ["适用+不适用","=SUM(H4:H219)+COUNTIF(F4:F219,\"否\")",TOTAL_MATERIAL_ROWS,"=COUNTA(A4:A219)",TOTAL_MATERIAL_ROWS,"适用拆分闭合"],
 ["有效+无效","=SUM(I4:I219)+SUM(J4:J219)",REQUIRED_TOTAL,"=SUM(H4:H219)",REQUIRED_TOTAL,"适用材料二分闭合"],
 ["关键+辅助缺口","=SUM(K4:K219)+SUM(L4:L219)",INVALID_TOTAL,"=SUM(J4:J219)",INVALID_TOTAL,"缺口关键性闭合"],
 ["问题状态拆分","=COUNTIF(G4:G219,\"缺失\")+COUNTIF(G4:G219,\"过期\")+COUNTIF(G4:G219,\"信息不一致\")",INVALID_TOTAL,"=SUM(J4:J219)",INVALID_TOTAL,"缺失+过期+不一致=无效"],
]
for row,(name,lf,lv,rf,rv,note) in enumerate(mchecks,253):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[16,12,10,20,10,10,12,12,12,12,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Merchant decision detail sheet
ws=wb.create_sheet("商家逐项判定")
headers=["商家ID","店铺名称","类目","品牌模式","申请日期","计划上线日","距上线天数","大促参与","计划门店数","注册资本万元","首批SKU","跨境进口","战略KA","合规异常","加急授权","重大触发数","加急触发数","层级路由","应提供材料","有效材料","无效材料","材料结论","材料完整率","指定提交角色","权限结论","提交结论","提交包类型","执行动作","责任岗位","SLA天数","处理截止日","店名长度","重大触发说明","加急触发说明"]
ws.cell(1,1,f"{ENTITY} · 24家入驻申请逐项判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,4):
    perm_expected=m["permission_result"]
    action=m["action"]
    vals=[m["id"],m["shop"],m["category"],m["brand_model"],m["app_date"],m["launch_date"],
      (f"=F{row}-'提交结论总览'!$B$3",m["days_to_launch"]),
      m["promo"],m["planned_stores"],float(m["capital"]),m["sku"],m["cross_border"],m["strategic"],m["compliance_exception"],m["urgent_auth"],
      (f"=IF(M{row}=\"是\",1,0)+IF(N{row}=\"是\",1,0)+IF(AND(L{row}=\"是\",C{row}=\"婴童食品\"),1,0)+IF(I{row}>='提交结论总览'!$B$9,1,0)+IF(J{row}>='提交结论总览'!$B$8,1,0)",m["major_trigger_count"]),
      (f"=IF(AND(H{row}=\"是\",G{row}<='提交结论总览'!$B$6),1,0)+IF(O{row}=\"是\",1,0)+IF(K{row}>='提交结论总览'!$B$7,1,0)",m["urgent_trigger_count"]),
      (f'=IF(P{row}>0,"重大路由",IF(Q{row}>0,"加急路由","普通路由"))',m["route"]),
      (f'=COUNTIFS(\'材料完整度复算\'!$B$4:$B$219,A{row},\'材料完整度复算\'!$F$4:$F$219,"是")',m["required_count"]),
      (f'=COUNTIFS(\'材料完整度复算\'!$B$4:$B$219,A{row},\'材料完整度复算\'!$F$4:$F$219,"是",\'材料完整度复算\'!$G$4:$G$219,"有效")',m["valid_count"]),
      (f'=S{row}-T{row}',m["invalid_count"]),
      (f'=IF(U{row}=0,"材料完整","材料补正")',m["material_result"]),
      (f'=T{row}/S{row}',m["completion_rate"]),
      m["assigned_role"],
      (f'=IF(OR(AND(R{row}="普通路由",OR(X{row}="入驻审核专员",X{row}="招商经理",X{row}="平台运营经理",X{row}="招商总监")),AND(R{row}="加急路由",OR(X{row}="招商经理",X{row}="平台运营经理",X{row}="招商总监")),AND(R{row}="重大路由",X{row}="招商总监")),"权限通过","权限不足")',perm_expected),
      (f'=IF(V{row}="材料补正","退回补件",IF(Y{row}="权限不足","移交重派","纳入提交包"))',m["submission_decision"]),
      (f'=IF(Z{row}="纳入提交包",IF(R{row}="普通路由","普通提交包",IF(R{row}="加急路由","加急提交包","重大提交包")),IF(Z{row}="退回补件","材料补件包","权限重派单"))',m["package_type"]),
      (f'=IF(Z{row}="纳入提交包","按层级路由提交审批包，并同步材料、路由因子与权限校验页",IF(Z{row}="退回补件","生成补件清单并退回商家，补齐后重新进入层级路由","移交最低授权角色或更高授权角色重新提交"))',action if m["submission_decision"]!="移交重派" else "移交最低授权角色或更高授权角色重新提交"),
      (f'=IF(Z{row}="退回补件","入驻审核专员",IF(Z{row}="移交重派","平台运营经理",IF(R{row}="普通路由","招商经理",IF(R{row}="加急路由","平台运营经理","招商总监"))))',m["owner"]),
      (f'=IF(Z{row}="退回补件",2,IF(Z{row}="移交重派",1,IF(R{row}="加急路由",1,IF(R{row}="普通路由",3,5))))',m["sla_days"]),
      (f"='提交结论总览'!$B$3+AD{row}",to_excel(m["due_date"])),
      (f'=LEN(B{row})',len(m["shop"])),
      (f'=IF(M{row}="是","战略KA",IF(N{row}="是","合规异常",IF(AND(L{row}="是",C{row}="婴童食品"),"进口婴童食品",IF(I{row}>=\'提交结论总览\'!$B$9,"多店经营",IF(J{row}>=\'提交结论总览\'!$B$8,"高注册资本","无")))))',m["major_reason"]),
      (f'=IF(AND(H{row}="是",G{row}<=\'提交结论总览\'!$B$6),"大促7天内上线",IF(O{row}="是","加急授权",IF(K{row}>=\'提交结论总览\'!$B$7,"首批SKU达到150","无")))',m["urgent_reason"])]
    fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:INT,9:INT,10:NUM2,11:INT,16:INT,17:INT,19:INT,20:INT,21:INT,23:PCT6,30:INT,31:"yyyy-mm-dd",32:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,24,14,14,14,14,12,10,12,14,10,10,10,10,10,12,12,12,12,12,12,12,14,16,12,12,16,62,16,10,14,10,18,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Route and structural statistics
ws=wb.create_sheet("路由统计与结构")
ws.cell(1,1,f"{ENTITY} · 层级路由统计与结构性分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["层级路由","商家数","占比","纳入提交包","退回补件","移交重派","注册资本合计万元","触发数合计"],1): put(ws,3,j,h,bold=True,fill=HDR)
for row,r in enumerate(ROUTE_ORDER,4):
    trigger_total=sum(m["major_trigger_count"] if r=="重大路由" else m["urgent_trigger_count"] if r=="加急路由" else 0 for m in MVALUES if m["route"]==r)
    vals=[r,
      (f'=COUNTIF(\'商家逐项判定\'!$R$4:$R$27,"{r}")',ROUTE_CNT[r]),
      (f'=B{row}/24',ROUTE_CNT[r]/TOTAL_MERCHANTS),
      (f'=COUNTIFS(\'商家逐项判定\'!$R$4:$R$27,"{r}",\'商家逐项判定\'!$Z$4:$Z$27,"纳入提交包")',sum(1 for m in MVALUES if m["route"]==r and m["submission_decision"]=="纳入提交包")),
      (f'=COUNTIFS(\'商家逐项判定\'!$R$4:$R$27,"{r}",\'商家逐项判定\'!$Z$4:$Z$27,"退回补件")',sum(1 for m in MVALUES if m["route"]==r and m["submission_decision"]=="退回补件")),
      (f'=COUNTIFS(\'商家逐项判定\'!$R$4:$R$27,"{r}",\'商家逐项判定\'!$Z$4:$Z$27,"移交重派")',sum(1 for m in MVALUES if m["route"]==r and m["submission_decision"]=="移交重派")),
      (f'=SUMIF(\'商家逐项判定\'!$R$4:$R$27,"{r}",\'商家逐项判定\'!$J$4:$J$27)',float(CAPITAL_BY_ROUTE[r])),
      (f'=SUMIF(\'商家逐项判定\'!$R$4:$R$27,"{r}",\'商家逐项判定\'!${"P" if r=="重大路由" else "Q"}$4:${"P" if r=="重大路由" else "Q"}$27)' if r!="普通路由" else "=0",trigger_total)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else NUM2 if j==7 else INT if j in (2,4,5,6,8) else None)
put(ws,7,1,"合计",bold=True); put(ws,7,2,("=SUM(B4:B6)",TOTAL_MERCHANTS),fmt=INT,bold=True); put(ws,7,3,("=SUM(C4:C6)",1.0),fmt=PCT6,bold=True)
put(ws,7,4,("=SUM(D4:D6)",SUBMITTED_TOTAL),fmt=INT,bold=True); put(ws,7,5,("=SUM(E4:E6)",DECISION_CNT["退回补件"]),fmt=INT,bold=True); put(ws,7,6,("=SUM(F4:F6)",DECISION_CNT["移交重派"]),fmt=INT,bold=True)
put(ws,7,7,("=SUM(G4:G6)",float(CAPITAL_TOTAL)),fmt=NUM2,bold=True)
put(ws,10,1,"触发因子分布",bold=True); ws.merge_cells("A10:H10")
for j,h in enumerate(["触发因子","类型","命中商家数","命中商家","规则位置","是否互斥覆盖","证据列","备注"],1): put(ws,11,j,h,bold=True,fill=HDR)
trigger_rows=[]
for k in ["战略KA","合规异常","进口婴童食品","多店经营","高注册资本"]:
    ids="、".join(m["id"] for m in MVALUES if m["major_flags"][k])
    trigger_rows.append([k,"重大",len(ids.split("、")) if ids else 0,ids,"附件01层级路由规则","单因子命中","商家逐项判定AG","任一命中即重大"])
for k in ["大促7天内上线","加急授权","首批SKU达到150"]:
    ids="、".join(m["id"] for m in MVALUES if not m["major_trigger_count"] and m["urgent_flags"][k])
    trigger_rows.append([k,"加急",len(ids.split("、")) if ids else 0,ids,"附件01层级路由规则","单因子命中","商家逐项判定AH","未命中重大后判定"])
for row,tr in enumerate(trigger_rows,12):
    vals=tr.copy(); vals[2]=(f'=COUNTIF(\'商家逐项判定\'!${"AG" if tr[1]=="重大" else "AH"}$4:${"AG" if tr[1]=="重大" else "AH"}$27,"{tr[0]}")',tr[2])
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==3 else None)
put(ws,21,1,"计数闭合校验",bold=True); ws.merge_cells("A21:F21")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
rchecks=[
 ("路由商家数","=SUM(B4:B6)",TOTAL_MERCHANTS,"=COUNTA('商家逐项判定'!A4:A27)",TOTAL_MERCHANTS,"普通+加急+重大=全部商家"),
 ("提交包拆分","=SUM(D4:D6)+SUM(E4:E6)+SUM(F4:F6)",TOTAL_MERCHANTS,"=COUNTA('商家逐项判定'!A4:A27)",TOTAL_MERCHANTS,"三类提交结论互斥"),
 ("注册资本桥接","=SUM(G4:G6)",float(CAPITAL_TOTAL),"=SUM('商家逐项判定'!J4:J27)",float(CAPITAL_TOTAL),"路由分组资本合计=全体合计"),
 ["重大触发因子数","=SUM(C12:C16)",sum(MAJOR_TRIGGER_CNT.values()),"=SUM('商家逐项判定'!P4:P27)",sum(m["major_trigger_count"] for m in MVALUES),"重大因子逐项归集"],
 ["加急触发因子数","=SUM(C17:C19)",sum(URGENT_TRIGGER_CNT.values()),"=SUMIF('商家逐项判定'!R4:R27,\"加急路由\",'商家逐项判定'!Q4:Q27)",sum(m["urgent_trigger_count"] for m in MVALUES if m["route"]=="加急路由"),"加急因子逐项归集"],
]
for row,(name,lf,lv,rf,rv,note) in enumerate(rchecks,23):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,30,1,"类目结构",bold=True); ws.merge_cells("A30:H30")
for j,h in enumerate(["类目","商家数","占比","材料补正数","纳入提交包数","加急或重大数","注册资本合计万元","结构含义"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,c in enumerate(CATEGORY_ORDER,32):
    vals=[c,
      (f'=COUNTIF(\'商家逐项判定\'!$C$4:$C$27,"{c}")',CATEGORY_CNT[c]),
      (f'=B{row}/24',CATEGORY_CNT[c]/TOTAL_MERCHANTS),
      (f'=COUNTIFS(\'商家逐项判定\'!$C$4:$C$27,"{c}",\'商家逐项判定\'!$Z$4:$Z$27,"退回补件")',sum(1 for m in MVALUES if m["category"]==c and m["submission_decision"]=="退回补件")),
      (f'=COUNTIFS(\'商家逐项判定\'!$C$4:$C$27,"{c}",\'商家逐项判定\'!$Z$4:$Z$27,"纳入提交包")',sum(1 for m in MVALUES if m["category"]==c and m["submission_decision"]=="纳入提交包")),
      (f'=COUNTIFS(\'商家逐项判定\'!$C$4:$C$27,"{c}",\'商家逐项判定\'!$R$4:$R$27,"加急路由")+COUNTIFS(\'商家逐项判定\'!$C$4:$C$27,"{c}",\'商家逐项判定\'!$R$4:$R$27,"重大路由")',sum(1 for m in MVALUES if m["category"]==c and m["route"] in ("加急路由","重大路由"))),
      (f'=SUMIF(\'商家逐项判定\'!$C$4:$C$27,"{c}",\'商家逐项判定\'!$J$4:$J$27)',float(CAPITAL_BY_CATEGORY[c])),
      "类目结构只用于观察，不改变三级路由规则"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else NUM2 if j==7 else INT if j in (2,4,5,6) else None)
autowidth(ws,[20,14,14,14,14,14,18,18]); wrap_all(ws,1)

# Permission verification sheet
ws=wb.create_sheet("权限矩阵校验")
ws.cell(1,1,f"{ENTITY} · 权限矩阵应用与越权校验").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["角色","普通路由","加急路由","重大路由","最低可提交层级","角色边界"],1): put(ws,3,j,h,bold=True,fill=HDR)
role_rows=[
 ["入驻审核专员","可提交","不可提交","不可提交","普通路由","只能提交普通路由"],
 ["品类运营","不可提交","不可提交","不可提交","无","不具备审批提交权限"],
 ["招商经理","可提交","可提交","不可提交","加急路由","不得提交重大路由"],
 ["平台运营经理","可提交","可提交","不可提交","加急路由","不得提交重大路由"],
 ["招商总监","可提交","可提交","可提交","重大路由","覆盖全部层级"]]
for row,rr in enumerate(role_rows,4):
    for j,v in enumerate(rr,1): put(ws,row,j,v)
put(ws,11,1,"逐户权限判定",bold=True); ws.merge_cells("A11:H11")
ph=["商家ID","层级路由","指定提交角色","权限结论","提交结论","最低提交角色","最终审批角色","权限处置"]
for j,h in enumerate(ph,1): put(ws,12,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+13; src=idx+4
    vals=[
      (f"='商家逐项判定'!A{src}",m["id"]),(f"='商家逐项判定'!R{src}",m["route"]),(f"='商家逐项判定'!X{src}",m["assigned_role"]),
      (f"='商家逐项判定'!Y{src}",m["permission_result"]),(f"='商家逐项判定'!Z{src}",m["submission_decision"]),
      (f'=IF(B{row}="普通路由","入驻审核专员",IF(B{row}="加急路由","招商经理","招商总监"))',m["min_submit_role"]),
      (f'=IF(B{row}="普通路由","招商经理",IF(B{row}="加急路由","平台运营经理","招商总监"))',m["final_approver"]),
      (f'=IF(D{row}="权限通过","角色覆盖路由","需重派至最低授权角色")',"角色覆盖路由" if m["permission_result"]=="权限通过" else "需重派至最低授权角色")]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,39,1,"权限汇总",bold=True); ws.merge_cells("A39:F39")
for j,h in enumerate(["权限结论","数量","占比","提交结论拆分","数量","说明"],1): put(ws,40,j,h,bold=True,fill=HDR)
for row,p in enumerate(PERMISSION_ORDER,41):
    vals=[p,(f'=COUNTIF($D$13:$D$36,"{p}")',PERMISSION_CNT[p]),(f'=B{row}/24',PERMISSION_CNT[p]/TOTAL_MERCHANTS),
          "纳入提交包",(f'=COUNTIFS($D$13:$D$36,"{p}",$E$13:$E$36,"纳入提交包")',sum(1 for m in MVALUES if m["permission_result"]==p and m["submission_decision"]=="纳入提交包")),"权限独立判定；材料补正优先于重派"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,5) else None)
put(ws,44,1,"闭合校验",bold=True)
put(ws,45,1,"权限结论合计"); put(ws,45,2,("=SUM(B41:B42)",TOTAL_MERCHANTS),fmt=INT); put(ws,45,3,("=COUNTA(A13:A36)",TOTAL_MERCHANTS),fmt=INT); put(ws,45,4,("=ROUND(B45-C45,2)",0),fmt=INT); put(ws,45,5,(f'=IF(ABS(D45)<0.005,"通过","失败")',"通过"))
autowidth(ws,[18,16,16,16,16,18,18,30]); wrap_all(ws,1)

# Submission package sheet
ws=wb.create_sheet("提交包编制")
ws.cell(1,1,f"{ENTITY} · 入驻审批提交包编制").font=TF; ws.merge_cells("A1:L1")
qh=["包编号","商家ID","店铺名称","层级路由","提交包类型","材料结论","缺件摘要","权限结论","最低提交角色","最终审批角色","处理截止日","执行动作"]
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+4; src=idx+4
    pkg_no=f'PKG-{idx+1:03d}'
    vals=[pkg_no,
      (f"='商家逐项判定'!A{src}",m["id"]),(f"='商家逐项判定'!B{src}",m["shop"]),(f"='商家逐项判定'!R{src}",m["route"]),(f"='商家逐项判定'!AA{src}",m["package_type"]),
      (f"='商家逐项判定'!V{src}",m["material_result"]),m["issue_summary"],(f"='商家逐项判定'!Y{src}",m["permission_result"]),
      (f"='权限矩阵校验'!F{idx+13}",m["min_submit_role"]),(f"='权限矩阵校验'!G{idx+13}",m["final_approver"]),(f"='商家逐项判定'!AE{src}",to_excel(m["due_date"])),(f"='商家逐项判定'!AB{src}",m["action"] if m["submission_decision"]!="移交重派" else "移交最低授权角色或更高授权角色重新提交")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==11 else None)
put(ws,30,1,"提交包类型汇总",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["提交包类型","数量","占比","对应处理","闭合口径","说明"],1): put(ws,31,j,h,bold=True,fill=HDR)
package_rows=["普通提交包","加急提交包","重大提交包","材料补件包","权限重派单"]
for row,p in enumerate(package_rows,32):
    vals=[p,(f'=COUNTIF($E$4:$E$27,"{p}")',PACKAGE_TYPE_CNT[p]),(f'=B{row}/24',PACKAGE_TYPE_CNT[p]/TOTAL_MERCHANTS),
          "提交审批" if p.endswith("提交包") else "补正或重派",(f'=SUM($B$32:$B$36)',TOTAL_MERCHANTS),"五类包互斥覆盖全部申请"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,5) else None)
put(ws,38,1,"包类型闭合",bold=True); put(ws,38,2,("=SUM(B32:B36)",TOTAL_MERCHANTS),fmt=INT); put(ws,38,3,("=COUNTA(B4:B27)",TOTAL_MERCHANTS),fmt=INT); put(ws,38,4,("=ROUND(B38-C38,2)",0),fmt=INT); put(ws,38,5,(f'=IF(ABS(D38)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,12,24,14,16,12,58,12,18,18,14,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# Structural observation sheet
ws=wb.create_sheet("结构性观察")
ws.cell(1,1,f"{ENTITY} · 大促前集中入驻结构性观察").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["观察主题","指标","数值","占比/规模","观察结论","管理动作","证据位置","边界"],1): put(ws,3,j,h,bold=True,fill=HDR)
# Material-gap table formulas are placed first so the summary rows can reference them.
put(ws,14,1,"材料缺口分布",bold=True); ws.merge_cells("A14:H14")
for j,h in enumerate(["材料代码","材料名称","关键性","缺口项数","缺失","过期","信息不一致","受影响商家"],1): put(ws,15,j,h,bold=True,fill=HDR)
for row,(code,name,criticality,rule) in enumerate(MATERIALS,16):
    invalid=ISSUE_MATERIAL_CNT[code]
    miss=sum(1 for r in MATERIAL_ROWS if r["code"]==code and r["applicable"] and r["status"]=="缺失")
    exp=sum(1 for r in MATERIAL_ROWS if r["code"]==code and r["applicable"] and r["status"]=="过期")
    mism=sum(1 for r in MATERIAL_ROWS if r["code"]==code and r["applicable"] and r["status"]=="信息不一致")
    ids="、".join(sorted({r["merchant"] for r in MATERIAL_ROWS if r["code"]==code and r["applicable"] and r["status"]!="有效"})) or "无"
    vals=[code,name,criticality,
      (f'=COUNTIFS(\'材料完整度复算\'!$C$4:$C$219,"{code}",\'材料完整度复算\'!$J$4:$J$219,1)',invalid),
      (f'=COUNTIFS(\'材料完整度复算\'!$C$4:$C$219,"{code}",\'材料完整度复算\'!$G$4:$G$219,"缺失")',miss),
      (f'=COUNTIFS(\'材料完整度复算\'!$C$4:$C$219,"{code}",\'材料完整度复算\'!$G$4:$G$219,"过期")',exp),
      (f'=COUNTIFS(\'材料完整度复算\'!$C$4:$C$219,"{code}",\'材料完整度复算\'!$G$4:$G$219,"信息不一致")',mism),ids]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (4,5,6,7) else None)
observations=[
 ["审批高峰","加急+重大商家",(f'=\'提交结论总览\'!B20+\'提交结论总览\'!B21',HIGH_ROUTE_TOTAL),(f'=C4/24',HIGH_ROUTE_RATE),"高峰层级占比高，普通队列不能吸收全部压力","加急与重大队列分开排班","提交结论总览/路由统计与结构","只描述本批次"],
 ["材料完整度","材料补正商家",(f'=COUNTIF(\'商家逐项判定\'!V4:V27,"材料补正")',MATERIAL_RESULT_CNT["材料补正"]),(f'=C5/24',MATERIAL_RESULT_CNT["材料补正"]/TOTAL_MERCHANTS),"补正商家集中在服务承诺、类目许可证与质检报告","先补关键材料，再补辅助材料","材料完整度复算","不核定金"],
 ["材料缺口","大促服务承诺书缺口",(f'=D22',ISSUE_MATERIAL_CNT["M07"]),(f'=C6/\'提交结论总览\'!B16',ISSUE_MATERIAL_CNT["M07"]/INVALID_TOTAL),"大促服务承诺书是最高频辅助缺口","对参加大促商家设置承诺书预检","结构性观察16:24","按缺口项计数"],
 ["权限边界","权限不足商家",(f'=COUNTIF(\'商家逐项判定\'!Y4:Y27,"权限不足")',PERMISSION_CNT["权限不足"]),(f'=C7/24',PERMISSION_CNT["权限不足"]/TOTAL_MERCHANTS),"加急和重大层级存在角色配置错配","按最低授权角色生成重派单","权限矩阵校验","材料补正优先"],
 ["提交转化","纳入提交包商家",(f'=COUNTIF(\'商家逐项判定\'!Z4:Z27,"纳入提交包")',DECISION_CNT["纳入提交包"]),(f'=C8/24',DECISION_CNT["纳入提交包"]/TOTAL_MERCHANTS),"大促前可提交对象不足全部申请的一半以上，需同步补件与重派","提交、补件、重派三线并行","提交包编制","不是入驻批准率"],
]
for row,obs in enumerate(observations,4):
    for j,v in enumerate(obs,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j==3 else None)
put(ws,10,1,"结构性结论",bold=True); ws.merge_cells("A10:H10")
structural_text=(
 f'本批{HIGH_ROUTE_TOTAL}家进入加急或重大路由，占{pct6(D(HIGH_ROUTE_TOTAL)/D(TOTAL_MERCHANTS))}；'
 f'{MATERIAL_RESULT_CNT["材料补正"]}家材料补正，适用材料无效{INVALID_TOTAL}项，其中关键缺口{CRITICAL_INVALID_TOTAL}项；'
 f'权限不足{PERMISSION_CNT["权限不足"]}家，但最终移交重派{DECISION_CNT["移交重派"]}家，因为材料补正优先。'
 f'大促服务承诺书缺口{ISSUE_MATERIAL_CNT["M07"]}项，是最高频单项缺口；审批运营应按“补件、重派、正式提交”三条队列并行推进。')
ws.cell(11,1,structural_text); ws.merge_cells("A11:H12"); ws.cell(11,1).alignment=Alignment(wrap_text=True,vertical="top")
autowidth(ws,[18,22,14,16,54,36,28,22]); wrap_all(ws,1)

# Audit notes and source snapshots
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:N1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("批次口径","冻结日2026-10-20；提交截止2026-10-24；大促首轮2026-10-31"),
 ("材料完整度","适用材料必须全部为有效；缺失、过期、信息不一致均为无效；不适用不计入基数"),
 ("路由优先级","重大路由优先于加急路由，加急路由优先于普通路由"),
 ("权限矩阵","角色必须覆盖层级路由；高级角色可覆盖低级层级，品类运营不具备提交权限"),
 ("提交优先级","材料补正优先于权限重派；只有材料完整且权限通过才纳入正式提交包"),
 ("精度口径","注册资本万元用Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数"),
 ("区隔","本题不做资质保证金核定，不混用常规月度或产业带保证金判例"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"商家主数据快照（附件02/05合并只读镜像）").font=TF; ws.merge_cells("A14:N14")
snap_headers=["商家ID","店铺名称","类目","品牌模式","申请日期","计划上线日","大促参与","计划门店数","注册资本万元","首批SKU","跨境进口","战略KA","指定提交角色","提交人"]
for j,h in enumerate(snap_headers,1): put(ws,15,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,16):
    vals=[m["id"],m["shop"],m["category"],m["brand_model"],m["app_date"],m["launch_date"],m["promo"],m["planned_stores"],float(m["capital"]),m["sku"],m["cross_border"],m["strategic"],m["assigned_role"],m["operator"]]
    fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",8:INT,9:NUM2,10:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(42,1,"权限矩阵快照").font=TF; ws.merge_cells("A42:F42")
for j,h in enumerate(["角色","普通路由","加急路由","重大路由","最低可提交层级","边界"],1): put(ws,43,j,h,bold=True,fill=HDR)
for row,rr in enumerate(role_rows,44):
    for j,v in enumerate(rr,1): put(ws,row,j,v)
autowidth(ws,[16,24,14,14,14,14,12,12,14,10,10,10,18,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="大促前集中入驻审批提交包.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute decisions from read-back evidence fields.
detail=wv["商家逐项判定"]
for idx,m in enumerate(MVALUES,4):
    route=detail.cell(idx,18).value
    material=detail.cell(idx,22).value
    perm=detail.cell(idx,25).value
    expected="退回补件" if material=="材料补正" else "移交重派" if perm=="权限不足" else "纳入提交包"
    assert expected == detail.cell(idx,26).value,(idx,expected,detail.cell(idx,26).value)
assert sum(wv["路由统计与结构"].cell(r,2).value for r in range(4,7)) == TOTAL_MERCHANTS
assert all(wv["材料完整度复算"].cell(r,4).value == 0 for r in range(253,258))
assert all(wv["路由统计与结构"].cell(r,4).value == 0 for r in range(23,28))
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
ids_by_route={r:"、".join(m["id"] for m in MVALUES if m["route"]==r) for r in ROUTE_ORDER}
ids_by_decision={x:"、".join(m["id"] for m in MVALUES if m["submission_decision"]==x) for x in DECISION_ORDER}
ids_by_permission={x:"、".join(m["id"] for m in MVALUES if m["permission_result"]==x) for x in PERMISSION_ORDER}
ids_by_material={x:"、".join(m["id"] for m in MVALUES if m["material_result"]==x) for x in MATERIAL_RESULT_ORDER}
RESULT_PCT={r:pct6(D(ROUTE_CNT[r])/D(TOTAL_MERCHANTS)) for r in ROUTE_ORDER}
DECISION_PCT={x:pct6(D(DECISION_CNT[x])/D(TOTAL_MERCHANTS)) for x in DECISION_ORDER}
PERMISSION_PCT={x:pct6(D(PERMISSION_CNT[x])/D(TOTAL_MERCHANTS)) for x in PERMISSION_ORDER}
MATERIAL_PCT={x:pct6(D(MATERIAL_RESULT_CNT[x])/D(TOTAL_MERCHANTS)) for x in MATERIAL_RESULT_ORDER}
TODAY=date.today().isoformat()
CLOSURE_DIFFS={
 "merchant_rows":len(MERCHANT_ROWS)-TOTAL_MERCHANTS,
 "material_rows":TOTAL_MATERIAL_ROWS-TOTAL_MERCHANTS*len(MATERIALS),
 "material_applicability":REQUIRED_TOTAL+NOT_APPLICABLE_TOTAL-TOTAL_MATERIAL_ROWS,
 "material_validity":VALID_TOTAL+INVALID_TOTAL-REQUIRED_TOTAL,
 "material_criticality":CRITICAL_INVALID_TOTAL+AUX_INVALID_TOTAL-INVALID_TOTAL,
 "material_issue_status":MISSING_TOTAL+EXPIRED_TOTAL+MISMATCH_TOTAL-INVALID_TOTAL,
 "route_count":sum(ROUTE_CNT.values())-TOTAL_MERCHANTS,
 "decision_count":sum(DECISION_CNT.values())-TOTAL_MERCHANTS,
 "permission_count":sum(PERMISSION_CNT.values())-TOTAL_MERCHANTS,
 "submitted_route_count":SUBMITTED_TOTAL-DECISION_CNT["纳入提交包"],
 "capital_route_bridge":float(money(sum(CAPITAL_BY_ROUTE.values()))-CAPITAL_TOTAL),
 "capital_category_bridge":float(money(sum(CAPITAL_BY_CATEGORY.values()))-CAPITAL_TOTAL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "merchant_total":TOTAL_MERCHANTS,"material_type_count":len(MATERIALS),"material_row_total":TOTAL_MATERIAL_ROWS,
 "required_material_total":REQUIRED_TOTAL,"not_applicable_material_total":NOT_APPLICABLE_TOTAL,
 "valid_material_total":VALID_TOTAL,"invalid_material_total":INVALID_TOTAL,
 "critical_invalid_total":CRITICAL_INVALID_TOTAL,"aux_invalid_total":AUX_INVALID_TOTAL,
 "missing_total":MISSING_TOTAL,"expired_total":EXPIRED_TOTAL,"mismatch_total":MISMATCH_TOTAL,
 "material_completion_rate":COMPLETE_RATE_TOTAL,"material_completion_rate_pct6":pct6(D(VALID_TOTAL)/D(REQUIRED_TOTAL)),
 "material_result_counts":{x:MATERIAL_RESULT_CNT[x] for x in MATERIAL_RESULT_ORDER},"material_result_ids":{x:ids_by_material[x].split("、") if ids_by_material[x] else [] for x in MATERIAL_RESULT_ORDER},"material_result_pct6":MATERIAL_PCT,
 "route_counts":{r:ROUTE_CNT[r] for r in ROUTE_ORDER},"route_ids":{r:ids_by_route[r].split("、") if ids_by_route[r] else [] for r in ROUTE_ORDER},"route_pct6":RESULT_PCT,
 "decision_counts":{x:DECISION_CNT[x] for x in DECISION_ORDER},"decision_ids":{x:ids_by_decision[x].split("、") if ids_by_decision[x] else [] for x in DECISION_ORDER},"decision_pct6":DECISION_PCT,
 "permission_counts":{x:PERMISSION_CNT[x] for x in PERMISSION_ORDER},"permission_ids":{x:ids_by_permission[x].split("、") if ids_by_permission[x] else [] for x in PERMISSION_ORDER},"permission_pct6":PERMISSION_PCT,
 "submitted_route_counts":SUBMITTED_ROUTE_CNT,"submitted_total":SUBMITTED_TOTAL,
 "high_route_total":HIGH_ROUTE_TOTAL,"high_route_rate_pct6":pct6(D(HIGH_ROUTE_TOTAL)/D(TOTAL_MERCHANTS)),
 "major_trigger_counts":MAJOR_TRIGGER_CNT,"urgent_trigger_counts":URGENT_TRIGGER_CNT,
 "issue_status_counts":dict(ISSUE_STATUS_CNT),"issue_material_counts":dict(ISSUE_MATERIAL_CNT),
 "capital_total_wan":float(CAPITAL_TOTAL),"capital_by_route_wan":{r:float(CAPITAL_BY_ROUTE[r]) for r in ROUTE_ORDER},"capital_by_category_wan":{c:float(CAPITAL_BY_CATEGORY[c]) for c in CATEGORY_ORDER},
}

skill_desc="平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。"
roles="招商运营专员、平台运营经理、生态运营、商家管理专员、品类运营"
ability_options="材料完整度核验 ||| 审批层级路由判定 ||| 权限矩阵应用 ||| 审批提交包输出 ||| 结构性观察 [5/5]"

prompt=f"""你是{ENTITY}招商运营专员。2026-10-20 18:00为双11前集中入驻审批批次冻结时点，需在2026-10-24 18:00前完成24家入驻申请的材料完整度核验、普通/加急/重大三级路由判定、权限矩阵应用与审批提交包编制，输出《大促前集中入驻审批提交包.xlsx》，供平台运营经理、招商经理和招商总监分层审批使用。

现提供：附件01入驻审批任务书与规则；附件02大促入驻申请清单（24家，含类目、品牌模式、计划上线日、大促参与、门店数、注册资本、SKU、跨境、战略KA、合规异常和加急授权）；附件03材料完整度明细（24家×9类材料，含适用状态与材料状态）；附件04层级路由因子台账；附件05权限矩阵与审批分工。

请完成：①逐户复算适用材料基数，剔除不适用项，将有效、缺失、过期、信息不一致分项归集；关键材料与辅助材料分开统计，任一适用材料无效即材料补正；②按重大优先、加急其次、普通兜底判定层级：战略KA、合规异常、进口婴童食品、计划门店数≥3、注册资本≥5000万元任一命中为重大；未命中重大时，大促参与且距上线≤7天、加急授权、首批SKU≥150任一命中为加急；③应用权限矩阵：入驻审核专员仅普通，品类运营无提交权限，招商经理和平台运营经理覆盖普通+加急，招商总监覆盖全部层级；④按“材料补正优先于权限重派、材料完整且权限通过才正式提交”输出纳入提交包、退回补件、移交重派三类结论；⑤编制逐户提交包，列明包类型、缺件摘要、最低提交角色、最终审批角色、SLA和处理截止日；⑥完成路由、材料、权限、提交包、类目结构和注册资本勾稽，并给出大促高峰、材料缺口和权限瓶颈的结构性观察。

注意：本题视角是材料完整度与审批路由，不做资质保证金核定，不混用常规月度批次或产业带批次的保证金判例。注册资本只作为重大路由触发因子。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；24家×9类材料=216行明细、适用/不适用、有效/无效、普通/加急/重大、三类提交结论必须全部闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《大促前集中入驻审批提交包》目标结论
（{ENTITY} · 双11前集中入驻审批批次 · 冻结时点2026-10-20 18:00）

一、总体结论
24家入驻申请完成216行材料明细核验，其中适用材料{REQUIRED_TOTAL}项、不适用{NOT_APPLICABLE_TOTAL}项；适用材料中有效{VALID_TOTAL}项、无效{INVALID_TOTAL}项，整体材料完整率{pct6(D(VALID_TOTAL)/D(REQUIRED_TOTAL))}。材料完整{MATERIAL_RESULT_CNT["材料完整"]}家、材料补正{MATERIAL_RESULT_CNT["材料补正"]}家。最终纳入提交包{DECISION_CNT["纳入提交包"]}家、退回补件{DECISION_CNT["退回补件"]}家、移交重派{DECISION_CNT["移交重派"]}家，三类合计24家，占比分别为{DECISION_PCT["纳入提交包"]}/{DECISION_PCT["退回补件"]}/{DECISION_PCT["移交重派"]}。

二、材料完整度
无效适用材料共{INVALID_TOTAL}项，其中关键材料缺口{CRITICAL_INVALID_TOTAL}项、辅助材料缺口{AUX_INVALID_TOTAL}项；按状态拆分为缺失{MISSING_TOTAL}项、过期{EXPIRED_TOTAL}项、信息不一致{MISMATCH_TOTAL}项。M07大促服务承诺书缺口{ISSUE_MATERIAL_CNT["M07"]}项，是最高频单项缺口；M03类目许可证和M05质检报告各{ISSUE_MATERIAL_CNT["M03"]}/{ISSUE_MATERIAL_CNT["M05"]}项。材料补正商家为{ids_by_material["材料补正"]}。

三、层级路由
普通路由{ROUTE_CNT["普通路由"]}家、加急路由{ROUTE_CNT["加急路由"]}家、重大路由{ROUTE_CNT["重大路由"]}家，占比{RESULT_PCT["普通路由"]}/{RESULT_PCT["加急路由"]}/{RESULT_PCT["重大路由"]}。重大触发逐项可追：战略KA{MAJOR_TRIGGER_CNT["战略KA"]}家、合规异常{MAJOR_TRIGGER_CNT["合规异常"]}家、进口婴童食品{MAJOR_TRIGGER_CNT["进口婴童食品"]}家、多店经营{MAJOR_TRIGGER_CNT["多店经营"]}家、高注册资本{MAJOR_TRIGGER_CNT["高注册资本"]}家。加急触发为7天内上线{URGENT_TRIGGER_CNT["大促7天内上线"]}家、加急授权{URGENT_TRIGGER_CNT["加急授权"]}家、首批SKU达到150{URGENT_TRIGGER_CNT["首批SKU达到150"]}家。加急及重大合计{HIGH_ROUTE_TOTAL}家，占{pct6(D(HIGH_ROUTE_TOTAL)/D(TOTAL_MERCHANTS))}，体现大促前审批高峰。

四、权限矩阵应用
权限通过{PERMISSION_CNT["权限通过"]}家、权限不足{PERMISSION_CNT["权限不足"]}家。权限不足商家为{ids_by_permission["权限不足"]}：A-03/A-17由入驻审核专员指定提交加急路由，A-05/A-19由招商经理指定提交重大路由，A-09由品类运营指定提交普通路由。A-19同时存在材料补正，按优先级先退回补件；其余A-03/A-05/A-09/A-17生成权限重派单。最低授权角色分别为普通=入驻审核专员、加急=招商经理、重大=招商总监。

五、审批提交包输出
纳入提交包{DECISION_CNT["纳入提交包"]}家，其中普通提交包{PACKAGE_TYPE_CNT["普通提交包"]}家、加急提交包{PACKAGE_TYPE_CNT["加急提交包"]}家、重大提交包{PACKAGE_TYPE_CNT["重大提交包"]}家。普通提交包为A-01/A-13/A-18/A-23，加急提交包为A-02/A-11/A-20，重大提交包为A-04/A-08/A-12/A-15/A-22。退回补件{DECISION_CNT["退回补件"]}家，逐一列明材料代码、状态和补齐要求；移交重派{DECISION_CNT["移交重派"]}家，逐一列明最低提交角色和最终审批角色。

六、结构性观察与闭合
注册资本合计{CAPITAL_TOTAL:.2f}万元，按普通/加急/重大分组桥接为{CAPITAL_BY_ROUTE["普通路由"]:.2f}/{CAPITAL_BY_ROUTE["加急路由"]:.2f}/{CAPITAL_BY_ROUTE["重大路由"]:.2f}万元，勾稽差0.00。大促前高峰层级集中、承诺书辅助缺口高频、加急/重大角色错配是本批三类结构风险。交付物须保留216行材料复算、24家逐项判定、触发因子分布、权限矩阵校验、提交包编制和结构性观察；所有计数、材料、权限、路由、提交包与注册资本勾稽差均为0.00。"""

steps=[
 "锁定批次口径：以2026-10-20 18:00为冻结时点、2026-10-24为提交截止，读取附件01的材料规则、三级路由优先级、提交结论口径与SLA。",
 "复算材料完整度：按24家×9类材料展开216行明细，依据类目、品牌模式、大促参与、门店数和跨境属性判断适用性；剔除不适用项后归集有效、缺失、过期、信息不一致，并区分关键/辅助缺口。",
 "判定层级路由：先归集战略KA、合规异常、进口婴童食品、多店经营、高注册资本五类重大因子；未命中重大时再归集7天内上线、加急授权、首批SKU达到150三类加急因子；剩余为普通路由。",
 "应用权限矩阵：将每户层级路由与指定提交角色比对，识别角色覆盖、越权提交和无权限提交；同时给出最低提交角色与最终审批角色。",
 "编制提交包：按材料补正优先、权限重派其次、正式提交最后的优先级输出三类结论，逐户生成包类型、缺件摘要、责任岗位、SLA、处理截止日与执行动作。",
 "闭合与观察：复核216行材料、适用/有效/无效、24家路由、权限、提交结论、包类型、类目结构与注册资本桥接，所有勾稽差为0；提炼大促高峰、材料缺口和权限瓶颈的结构性观察。",
]

rubrics=[
 ["材料适用性与完整度复算正确","24家×9类材料=216行；适用/不适用、有效/无效必须逐行闭合；适用材料、有效材料、无效材料数量须与交付物一致","材料完整度是提交前置门禁，适用性判断错误会直接改变提交结论","附件01材料规则、附件03材料明细、交付物材料完整度复算",f"216行；适用{REQUIRED_TOTAL}、不适用{NOT_APPLICABLE_TOTAL}、有效{VALID_TOTAL}、无效{INVALID_TOTAL}，容差±0","允许调整表结构，但逐材料代码、逐户适用状态和状态原因必须可追溯","只按固定9项计数、不剔除不适用项，或把过期/不一致当作有效——完整度错误"],
 ["关键与辅助缺口分层正确","无效材料须拆为关键缺口和辅助缺口；关键缺口、辅助缺口、状态拆分均须闭合","关键材料与辅助材料的补正 urgency 和风险不同，不能混为一个总数","附件01材料规则、附件03材料明细、交付物材料完整度复算",f"关键{CRITICAL_INVALID_TOTAL}项、辅助{AUX_INVALID_TOTAL}项；缺失{MISSING_TOTAL}/过期{EXPIRED_TOTAL}/不一致{MISMATCH_TOTAL}，容差±0","允许增加材料风险等级说明，但不得改变关键/辅助原始定义","只报告缺失、不报告过期和信息不一致，或不区分关键与辅助——缺口分层失败"],
 ["层级路由三档判定正确","普通/加急/重大路由必须互斥且合计24；重大优先于加急、加急优先于普通","层级路由决定审批链、SLA和授权边界，是本题核心判断","附件01层级路由规则、附件04因子台账、交付物商家逐项判定/路由统计与结构",f"普通{ROUTE_CNT['普通路由']}、加急{ROUTE_CNT['加急路由']}、重大{ROUTE_CNT['重大路由']}；合计24，容差±0","允许列多个触发因子，但最终层级必须符合优先级且互斥","把加急优先于重大、按计划上线日单因子判全部，或路由类别重叠——路由错误"],
 ["重大路由触发因子识别正确","战略KA、合规异常、进口婴童食品、计划门店数≥3、注册资本≥5000万元五类因子逐项归集","重大路由涉及合规和高风险商家，漏判会 bypass 招商总监审批","附件02申请清单、附件04路由因子台账、交付物路由统计与结构",f"五类重大因子命中{MAJOR_TRIGGER_CNT['战略KA']}/{MAJOR_TRIGGER_CNT['合规异常']}/{MAJOR_TRIGGER_CNT['进口婴童食品']}/{MAJOR_TRIGGER_CNT['多店经营']}/{MAJOR_TRIGGER_CNT['高注册资本']}家，容差±0","允许展示原始多因子叠加，但不得遗漏进口婴童食品的复合条件","只看注册资本或战略KA，忽略跨境+婴童食品、多店经营、合规异常——重大漏判"],
 ["加急路由触发因子识别正确","未命中重大后，大促参与且距上线≤7天、加急授权、首批SKU≥150任一命中为加急","加急是双11前集中审批的时效机制，必须以冻结日和计划上线日复算","附件02申请清单、附件04路由因子台账、交付物商家逐项判定",f"7天内上线{URGENT_TRIGGER_CNT['大促7天内上线']}、加急授权{URGENT_TRIGGER_CNT['加急授权']}、SKU阈值{URGENT_TRIGGER_CNT['首批SKU达到150']}，容差±0","允许用自然语言解释时效，但日期差须按冻结日复算","用当前日期替代冻结日、忽略未命中重大前提或漏看SKU阈值——加急误判"],
 ["权限矩阵应用正确","入驻审核专员仅普通、品类运营无提交权限、招商经理/平台运营经理覆盖普通+加急、招商总监覆盖全部；权限通过/不足必须逐户判定","权限边界防止越级提交和审批链失效，不能只看材料是否齐全","附件05权限矩阵与审批分工、交付物权限矩阵校验",f"权限通过{PERMISSION_CNT['权限通过']}、权限不足{PERMISSION_CNT['权限不足']}；权限不足为{ids_by_permission['权限不足']}，容差±0","允许高级角色覆盖低级层级，但矩阵明文禁止的角色不得放行","把品类运营当可提交、让招商经理提交重大路由，或忽略入驻审核专员不能提交加急——权限错误"],
 ["提交结论优先级正确","材料补正优先于权限重派；只有材料完整且权限通过才纳入提交包；三类结论互斥合计24","提交结论是把材料、路由、权限三类门禁合成可执行动作的关键","附件01提交口径、交付物商家逐项判定/提交包编制",f"纳入提交包{DECISION_CNT['纳入提交包']}、退回补件{DECISION_CNT['退回补件']}、移交重派{DECISION_CNT['移交重派']}；合计24，容差±0","允许在重派单中同时提示补件风险，但最终主结论必须遵守材料优先","先按权限重派再看材料，或把材料补正商家放入正式提交包——优先级错误"],
 ["审批提交包内容完整","逐户提交包须含包编号、商家、路由、包类型、材料结论、缺件摘要、权限结论、最低提交角色、最终审批角色、截止日和动作","审批提交包是执行载体，缺少角色或缺件信息会导致审批链无法落地","交付物提交包编制、附件05审批链与SLA",f"普通/加急/重大提交包为{PACKAGE_TYPE_CNT['普通提交包']}/{PACKAGE_TYPE_CNT['加急提交包']}/{PACKAGE_TYPE_CNT['重大提交包']}；材料补件包{PACKAGE_TYPE_CNT['材料补件包']}、权限重派单{PACKAGE_TYPE_CNT['权限重派单']}，容差±0","允许增加附件索引或审批意见栏，但不得缺少最低提交角色、最终审批角色和缺件摘要","只给商家名单不编制包、缺少年限/角色/缺件摘要，或包类型与提交结论不一致——输出不完整"],
 ["统计闭合、舍入与精度正确","216行材料、24家路由/权限/结论/包类型、类目结构与注册资本均须闭合；注册资本两位小数，百分比6位小数，所有勾稽差=0.00","审批报告必须可复算，勾稽差和精度决定批次审计可信度","交付物材料完整度复算/路由统计与结构/权限矩阵校验/提交包编制",f"注册资本合计{CAPITAL_TOTAL:.2f}万元，路由桥接{CAPITAL_BY_ROUTE['普通路由']:.2f}/{CAPITAL_BY_ROUTE['加急路由']:.2f}/{CAPITAL_BY_ROUTE['重大路由']:.2f}；勾稽差0.00，金额容差±0.01","允许增加更多校验视图，但不得改变分母、互斥分类或精度","类别重叠、总数不等于24/216、金额桥接差非零或百分比只保留2位——统计失败"],
 ["结构性观察与运营建议（加分项）","基于实算结果提出至少1条结构性观察，如加急+重大占比、大促服务承诺书缺口、权限不足角色错配或提交/补件/重派三线并行","加分项考察把审批底稿转化为大促前排班、补件预检和权限治理能力","交付物结构性观察/提交结论总览",f"观察须引用具体数字，例如加急+重大{HIGH_ROUTE_TOTAL}家、服务承诺书缺口{ISSUE_MATERIAL_CNT['M07']}项、权限不足{PERMISSION_CNT['权限不足']}家；不得空泛","允许其他等价洞察，如类目结构或关键材料缺口治理，但必须由表内数字支撑","只复述结论、无数据支撑，或建议绕开权限矩阵直接提交——不构成加分"],
]

spec={
 "tid":TID,"s2":"平台招商工作流","s3":"提交商家入驻审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年平台招商运营、入驻审批与商家生态治理经验，主导过双11前集中入驻审批批次；熟悉材料完整度核验、普通/加急/重大三级路由、权限矩阵、审批提交包编制、跨角色SLA编排与结构性风险复盘；能够把申请、材料、路由因子和分工台账转化为可审计、可复算、可执行的审批提交底稿。",
 "prompt":prompt,
 "attach_list":"附件01_入驻审批任务书与规则.xlsx；附件02_大促入驻申请清单.xlsx；附件03_材料完整度明细.xlsx；附件04_层级路由因子台账.xlsx；附件05_权限矩阵与审批分工.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为集中入驻审批不是单表资格审核。附件01固化材料适用规则、三级路由优先级、提交结论和SLA；附件02提供24家申请主的类目、品牌、上线、门店、注册资本、SKU、跨境、战略KA与异常因子；附件03提供24家×9类材料的适用与状态明细；附件04提供路由因子复算台账；附件05提供权限矩阵、审批链和指定提交分工。缺任一附件，材料基数、层级路由、权限边界或提交包结论均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"大促前集中入驻审批提交包.xlsx（deliverables/，8个工作表：提交结论总览/材料完整度复算/商家逐项判定/路由统计与结构/权限矩阵校验/提交包编制/结构性观察/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出批次口径、材料和结论指标；材料完整度复算保留216行明细及24家汇总；逐项判定保留路由因子、权限矩阵和提交优先级；路由统计与结构闭合三级路由、触发因子、类目结构和注册资本；权限矩阵校验逐户识别越权；提交包编制输出五类包和处理动作；结构性观察沉淀大促高峰、材料缺口与权限瓶颈；说明表保存源数据快照。该底稿是分层审批、补件通知和权限重派的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"招商运营专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="材料完整度核验 \\|\\|\\| 审批层级路由判定 \\|\\|\\| 权限矩阵应用 \\|\\|\\| 审批提交包输出 \\|\\|\\| 结构性观察 [5/5]"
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

棉朵BloomBaby 双11前集中入驻审批批次。冻结时点为2026-10-20 18:00，对象是24家入驻申请。任务链路为材料适用性复算→完整度核验→普通/加急/重大三级路由→权限矩阵应用→提交包输出→结构性观察与勾稽闭合。

## 与同波其他题区隔

- 本题视角是**材料完整度、审批层级路由、权限矩阵与提交包输出**。
- 本题不做资质审核细化、保证金核定或审批结论核定；注册资本只作为重大路由触发因子。
- 与 T3 常规月度批次、T5 产业带集中批次的“资质+保证金”视角严格区隔，判例不得混用。
- 场景锚点为双11前集中入驻高峰，不是常规月度入驻审批、产业带商家准入或签约材料核验。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二B契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 入驻申请：{TOTAL_MERCHANTS}家；材料明细：{TOTAL_MATERIAL_ROWS}行；适用{REQUIRED_TOTAL}项、有效{VALID_TOTAL}项、无效{INVALID_TOTAL}项。
- 材料结论：材料完整{MATERIAL_RESULT_CNT["材料完整"]}家、材料补正{MATERIAL_RESULT_CNT["材料补正"]}家。
- 层级路由：普通{ROUTE_CNT["普通路由"]}、加急{ROUTE_CNT["加急路由"]}、重大{ROUTE_CNT["重大路由"]}，合计{sum(ROUTE_CNT.values())}。
- 权限矩阵：权限通过{PERMISSION_CNT["权限通过"]}家、权限不足{PERMISSION_CNT["权限不足"]}家。
- 提交结论：纳入提交包{DECISION_CNT["纳入提交包"]}、退回补件{DECISION_CNT["退回补件"]}、移交重派{DECISION_CNT["移交重派"]}。
- 注册资本：合计{CAPITAL_TOTAL:.2f}万元；路由桥接差{CLOSURE_DIFFS["capital_route_bridge"]:.2f}万元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_入驻审批任务书与规则.xlsx、附件02_大促入驻申请清单.xlsx、附件03_材料完整度明细.xlsx、附件04_层级路由因子台账.xlsx、附件05_权限矩阵与审批分工.xlsx
- `deliverables/`（1）：大促前集中入驻审批提交包.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
| 场景 | 双11前集中入驻审批：材料完整度核验、普通/加急/重大三级路由、权限矩阵与提交包输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：材料完整度核验、审批层级路由判定、权限矩阵应用、审批提交包输出、结构性观察。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-10-20 18:00；提交截止：2026-10-24 18:00；大促首轮：2026-10-31。
- 对象：24家入驻申请、24×9=216行材料明细。
- 材料：适用材料全部为有效才算材料完整；缺失、过期、信息不一致均为无效。
- 路由：重大优先于加急，加急优先于普通；重大/加急触发因子逐项留痕。
- 权限：入驻审核专员仅普通，品类运营无提交权限，招商经理/平台运营经理覆盖普通+加急，招商总监覆盖全部层级。
- 提交优先级：材料补正优先于权限重派；材料完整且权限通过才纳入正式提交包。

## 与同波题目的实质区隔

本题是组二B“材料路由视角”。T3是常规月度批次，T5是产业带集中批次，二者均采用组二A“资质审核、保证金核定、审批结论”视角。本题不核定保证金、不判断资质等级、不输出开户付款结论；注册资本仅作为重大路由触发因子。三题判例和评分依据不得混用。

## 关键数字（stats.json实算）

- 材料：{TOTAL_MATERIAL_ROWS}行=适用{REQUIRED_TOTAL}+不适用{NOT_APPLICABLE_TOTAL}；适用材料=有效{VALID_TOTAL}+无效{INVALID_TOTAL}。
- 材料缺口：关键{CRITICAL_INVALID_TOTAL}项、辅助{AUX_INVALID_TOTAL}项；缺失{MISSING_TOTAL}、过期{EXPIRED_TOTAL}、信息不一致{MISMATCH_TOTAL}。
- 路由：普通{ROUTE_CNT["普通路由"]}、加急{ROUTE_CNT["加急路由"]}、重大{ROUTE_CNT["重大路由"]}；闭合差{CLOSURE_DIFFS["route_count"]}。
- 权限：通过{PERMISSION_CNT["权限通过"]}、不足{PERMISSION_CNT["权限不足"]}；不足为{ids_by_permission["权限不足"]}。
- 提交：纳入{DECISION_CNT["纳入提交包"]}、补件{DECISION_CNT["退回补件"]}、重派{DECISION_CNT["移交重派"]}；闭合差{CLOSURE_DIFFS["decision_count"]}。
- 提交包：普通{PACKAGE_TYPE_CNT["普通提交包"]}、加急{PACKAGE_TYPE_CNT["加急提交包"]}、重大{PACKAGE_TYPE_CNT["重大提交包"]}、材料补件{PACKAGE_TYPE_CNT["材料补件包"]}、权限重派{PACKAGE_TYPE_CNT["权限重派单"]}。
- 注册资本：合计{CAPITAL_TOTAL:.2f}万元；路由桥接{CAPITAL_BY_ROUTE["普通路由"]:.2f}/{CAPITAL_BY_ROUTE["加急路由"]:.2f}/{CAPITAL_BY_ROUTE["重大路由"]:.2f}万元，桥接差{CLOSURE_DIFFS["capital_route_bridge"]:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_入驻审批任务书与规则.xlsx、附件02_大促入驻申请清单.xlsx、附件03_材料完整度明细.xlsx、附件04_层级路由因子台账.xlsx、附件05_权限矩阵与审批分工.xlsx
- deliverables/：大促前集中入驻审批提交包.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"submission_deadline":SUBMISSION_DEADLINE.isoformat(),"campaign_start":CAMPAIGN_START.isoformat(),
 "urgent_days_threshold":URGENT_DAYS,"large_sku_threshold":LARGE_SKU,"major_capital_threshold_wan":float(MAJOR_CAPITAL),"major_store_threshold":MAJOR_STORES,
 "merchant_summary":{m["id"]:dict(shop=m["shop"],category=m["category"],brand_model=m["brand_model"],days_to_launch=m["days_to_launch"],required_count=m["required_count"],valid_count=m["valid_count"],invalid_count=m["invalid_count"],material_result=m["material_result"],issue_summary=m["issue_summary"],route=m["route"],major_reason=m["major_reason"],urgent_reason=m["urgent_reason"],assigned_role=m["assigned_role"],permission_result=m["permission_result"],submission_decision=m["submission_decision"],package_type=m["package_type"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat()) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","routes":stats["route_counts"],"decisions":stats["decision_counts"],"required_material_total":REQUIRED_TOTAL,"invalid_material_total":INVALID_TOTAL,"capital_total_wan":stats["capital_total_wan"]},ensure_ascii=False))
