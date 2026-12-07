#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037425338814244 常规月度混合类目商家入驻审批批次。"""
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

TID = "7709037425338814244"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW_DATE = date(2026, 11, 30)
BATCH_CLOSE = date(2026, 12, 5)
LICENSE_MIN_DAYS = 90
AUTH_MIN_DAYS = 90
QUAL_MIN_DAYS = 60
CREDIT_MIN = 70
BATCH_LEVEL_MATERIALS = 4
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 申请主数据：id, 店铺, 主营类目, 二级类目1, 二级类目2, 店铺类型, 主体类型, 申请日期,
# 执照状态, 执照剩余天数, 商标权利类型, 授权链完整, 授权剩余天数, 专项资质状态,
# 专项资质剩余天数, 法人实名, 银行账户核验, 账户状态, 信用分, 严重违规数, 司法风险, 材料不一致项, 已预缴保证金
APP_ROWS = [
("A-01","星贝母婴旗舰店","玩具早教","婴童服饰","无","旗舰店","企业","2026-11-03","有效",260,"自有",1,720,"有效",220,"通过","已核验","正常",92,0,"否",0,20000),
("A-02","安哺喂养用品店","喂养用品","无","无","专卖店","企业","2026-11-04","有效",300,"自有",1,540,"有效",180,"通过","已核验","正常",88,0,"否",0,15000),
("A-03","童衣云仓专营店","婴童服饰","玩具早教","无","专营店","企业","2026-11-05","有效",210,"二级授权",0,200,"有效",180,"通过","已核验","正常",86,0,"否",0,0),
("A-04","柔净婴童洗护店","洗护用品","无","无","旗舰店","企业","2026-11-05","有效",280,"一级授权",1,300,"有效",200,"通过","已核验","正常",91,0,"否",0,30000),
("A-05","乐栎玩具专营店","玩具早教","无","无","专营店","企业","2026-11-06","有效",230,"自有",1,400,"临期",45,"通过","已核验","正常",89,0,"否",0,10000),
("A-06","青眠家居寝居店","家居寝居","婴童服饰","无","专卖店","企业","2026-11-09","有效",240,"自有",1,410,"有效",160,"通过","已核验","正常",90,0,"否",0,20000),
("A-07","果初辅食旗舰店","母婴食品","喂养用品","无","旗舰店","企业","2026-11-10","有效",310,"自有",1,620,"有效",240,"通过","已核验","正常",93,0,"否",0,25000),
("A-08","棉森婴童服饰店","婴童服饰","无","无","专卖店","企业","2026-11-11","有效",330,"自有",1,540,"有效",210,"通过","已核验","正常",90,0,"否",0,20000),
("A-09","沐禾母婴用品店","洗护用品","喂养用品","无","专营店","企业","2026-11-12","有效",260,"自有",1,390,"有效",180,"通过","未核验","正常",87,0,"否",0,0),
("A-10","稚趣早教玩具店","玩具早教","母婴食品","无","专营店","企业","2026-11-13","有效",220,"自有",1,500,"缺失",0,"通过","已核验","正常",84,0,"否",0,50000),
("A-11","暖宝喂养专营店","喂养用品","无","无","专营店","企业","2026-11-16","有效",295,"一级授权",1,280,"有效",190,"通过","已核验","正常",87,0,"否",0,30000),
("A-12","澄净洗护旗舰店","洗护用品","家居寝居","无","旗舰店","企业","2026-11-17","有效",270,"自有",1,480,"有效",205,"通过","已核验","正常",92,0,"否",0,15000),
("A-13","布谷婴童家居店","家居寝居","无","无","专卖店","企业","2026-11-18","有效",75,"自有",1,360,"有效",170,"通过","已核验","正常",85,0,"否",0,20000),
("A-14","米粒孕婴食品店","母婴食品","无","无","旗舰店","企业","2026-11-19","有效",240,"自有",1,520,"有效",200,"通过","已核验","正常",81,0,"是",0,0),
("A-15","星桥母婴集合店","婴童服饰","洗护用品","喂养用品","专营店","企业","2026-11-20","有效",245,"一级授权",1,260,"有效",190,"通过","已核验","正常",86,0,"否",1,30000),
("A-16","禾安婴童用品店","喂养用品","家居寝居","无","专卖店","企业","2026-11-23","有效",235,"二级授权",1,50,"有效",185,"通过","已核验","正常",88,0,"否",0,10000),
("A-17","小满亲子生活店","玩具早教","无","无","专卖店","企业","2026-11-24","有效",80,"自有",1,380,"有效",175,"通过","未核验","正常",83,0,"否",0,20000),
("A-18","蓝川母婴专营店","洗护用品","无","无","专营店","企业","2026-11-25","有效",250,"一级授权",1,280,"有效",180,"通过","已核验","冻结",79,0,"否",2,30000),
("A-19","橘宝婴童食品店","母婴食品","婴童服饰","无","专营店","个体工商户","2026-11-26","有效",210,"自有",1,450,"有效",170,"通过","已核验","正常",68,1,"否",0,25000),
("A-20","鹿鸣母婴优选店","家居寝居","玩具早教","无","专卖店","企业","2026-11-27","有效",255,"一级授权",1,330,"有效",175,"通过","已核验","正常",88,0,"否",0,20000),
]

CATEGORY_DEPOSIT = {
    "母婴食品": Decimal("50000.00"),
    "喂养用品": Decimal("30000.00"),
    "洗护用品": Decimal("30000.00"),
    "婴童服饰": Decimal("20000.00"),
    "玩具早教": Decimal("20000.00"),
    "家居寝居": Decimal("20000.00"),
    "无": Decimal("0.00"),
}
CRITERIA = [
 ("Q1","主体资质有效","营业执照状态有效且剩余≥90天；母婴食品类目主体必须为企业"),
 ("Q2","品牌权利有效","自有或授权商标权利有效，授权链完整且授权剩余≥90天"),
 ("Q3","类目专项资质","专项资质状态有效且剩余≥60天；缺失或过期为阻断缺陷"),
 ("Q4","账户实名合规","法人实名通过、银行账户已核验且账户状态正常"),
 ("Q5","信用风险准入","信用分≥70、严重违规数为0且无司法风险"),
 ("Q6","材料一致性","申请、证照、授权与账户材料不一致项为0；1项可补正，≥2项阻断"),
]
RESULT_ORDER = ["同意入驻","补正后复审","不予通过"]
LEVEL_ORDER = ["L1标准审批","L2经理复核","L3总监审批"]
SCOPE_ORDER = ["本批提交","会签后提交","暂缓提交","不纳入提交"]
PAY_ORDER = ["已足额","部分缴纳","未缴纳"]
OWNER = {"L1标准审批":"入驻审核专员","L2经理复核":"招商经理","L3总监审批":"招商总监"}
SLA = {"L1标准审批":2,"L2经理复核":3,"L3总监审批":5}
NEXT_ACTION = {
 "本批提交":"按批次清单提交入驻审批",
 "会签后提交":"完成总监会签后提交",
 "暂缓提交":"发送补正通知并排期复审",
 "不纳入提交":"归档驳回意见并通知商家",
}


def evaluate_application(row):
    (aid,shop,primary,sec1,sec2,store,subject,appday,lic_status,lic_days,tm,chain,auth_days,
     qual_status,qual_days,realname,bank,acct,credit,severe,judicial,mismatch,prepaid) = row
    categories = [x for x in (primary,sec1,sec2) if x != "无"]
    dep_required = money(max(CATEGORY_DEPOSIT[x] for x in categories))
    prepaid_d = money(prepaid)
    dep_outstanding = money(dep_required - prepaid_d)
    res = {}
    sev = {}
    res["Q1"] = lic_status == "有效" and lic_days >= LICENSE_MIN_DAYS and (primary != "母婴食品" or subject == "企业")
    sev["Q1"] = "无" if res["Q1"] else ("阻断" if lic_status != "有效" or (primary == "母婴食品" and subject != "企业") else "可补正")
    res["Q2"] = tm != "无授权" and chain == 1 and auth_days >= AUTH_MIN_DAYS
    sev["Q2"] = "无" if res["Q2"] else "可补正"
    res["Q3"] = qual_status == "有效" and qual_days >= QUAL_MIN_DAYS
    sev["Q3"] = "无" if res["Q3"] else ("阻断" if qual_status in ("缺失","过期") else "可补正")
    res["Q4"] = realname == "通过" and bank == "已核验" and acct == "正常"
    sev["Q4"] = "无" if res["Q4"] else ("阻断" if acct != "正常" else "可补正")
    res["Q5"] = credit >= CREDIT_MIN and severe == 0 and judicial == "否"
    sev["Q5"] = "无" if res["Q5"] else "阻断"
    res["Q6"] = mismatch == 0
    sev["Q6"] = "无" if res["Q6"] else ("阻断" if mismatch >= 2 else "可补正")
    pass_count = sum(1 for ok in res.values() if ok)
    fail_count = len(CRITERIA) - pass_count
    block_count = sum(1 for x in sev.values() if x == "阻断")
    corr_count = sum(1 for x in sev.values() if x == "可补正")
    audit_result = "阻断" if block_count else ("补正" if corr_count else "通过")
    conclusion = "不予通过" if block_count else ("补正后复审" if corr_count else "同意入驻")
    category_count = len(categories)
    if block_count > 0 or dep_required >= Decimal("50000.00") or category_count >= 3:
        level = "L3总监审批"
    elif corr_count > 0 or category_count == 2:
        level = "L2经理复核"
    else:
        level = "L1标准审批"
    if conclusion == "不予通过":
        scope = "不纳入提交"
    elif conclusion == "补正后复审":
        scope = "暂缓提交"
    elif level == "L3总监审批":
        scope = "会签后提交"
    else:
        scope = "本批提交"
    if prepaid_d == 0:
        pay_status = "未缴纳"
    elif dep_outstanding == 0:
        pay_status = "已足额"
    else:
        pay_status = "部分缴纳"
    if scope in ("本批提交","会签后提交"):
        material_base = 5
    elif scope == "暂缓提交":
        material_base = 3
    else:
        material_base = 2
    due = REVIEW_DATE + timedelta(days=SLA[level])
    return dict(id=aid,shop=shop,primary=primary,sec1=sec1,sec2=sec2,categories=categories,
                category_count=category_count,store_type=store,subject_type=subject,application_date=dt(appday),
                license_status=lic_status,license_days=lic_days,trademark_status=tm,auth_chain_complete=chain,
                auth_days=auth_days,qual_status=qual_status,qual_days=qual_days,realname=realname,bank_status=bank,
                account_status=acct,credit_score=credit,severe_violations=severe,judicial_risk=judicial,
                mismatch_count=mismatch,prepaid=prepaid_d,deposit_required=dep_required,deposit_outstanding=dep_outstanding,
                criteria=res,severity=sev,criteria_pass_count=pass_count,criteria_fail_count=fail_count,
                block_count=block_count,correctable_count=corr_count,audit_result=audit_result,conclusion=conclusion,
                approval_level=level,submission_scope=scope,payment_status=pay_status,material_base=material_base,
                owner=OWNER[level],sla_days=SLA[level],due_date=due,next_action=NEXT_ACTION[scope],
                priority={"L3总监审批":1,"L2经理复核":2,"L1标准审批":3}[level])

APPS = [evaluate_application(r) for r in APP_ROWS]
BY_ID = {m["id"]:m for m in APPS}
CNT = Counter(m["conclusion"] for m in APPS)
LEVEL_CNT = Counter(m["approval_level"] for m in APPS)
SCOPE_CNT = Counter(m["submission_scope"] for m in APPS)
PAY_CNT = Counter(m["payment_status"] for m in APPS)
CRIT_PASS = {k:sum(1 for m in APPS if m["criteria"][k]) for k,_n,_d in CRITERIA}
CRIT_FAIL = {k:len(APPS)-CRIT_PASS[k] for k,_n,_d in CRITERIA}
TOTAL_CRIT = len(APPS) * len(CRITERIA)
TOTAL_PASS = sum(m["criteria_pass_count"] for m in APPS)
TOTAL_FAIL = TOTAL_CRIT - TOTAL_PASS
PASS_COUNT_DIST = Counter(m["criteria_pass_count"] for m in APPS)
BLOCK_TOTAL = sum(m["block_count"] for m in APPS)
CORR_TOTAL = sum(m["correctable_count"] for m in APPS)
DEP = dict(
    required=sum((m["deposit_required"] for m in APPS), Decimal("0.00")),
    prepaid=sum((m["prepaid"] for m in APPS), Decimal("0.00")),
    outstanding=sum((m["deposit_outstanding"] for m in APPS), Decimal("0.00")),
)
DEP_TIER_CNT = Counter(int(m["deposit_required"]) for m in APPS)
DEP_TIER_REQUIRED = {tier:sum((m["deposit_required"] for m in APPS if int(m["deposit_required"]) == tier), Decimal("0.00")) for tier in sorted(DEP_TIER_CNT)}
DEP_TIER_PREPAID = {tier:sum((m["prepaid"] for m in APPS if int(m["deposit_required"]) == tier), Decimal("0.00")) for tier in sorted(DEP_TIER_CNT)}
DEP_TIER_OUTSTANDING = {tier:sum((m["deposit_outstanding"] for m in APPS if int(m["deposit_required"]) == tier), Decimal("0.00")) for tier in sorted(DEP_TIER_CNT)}
MIXED_COUNT = sum(1 for m in APPS if m["category_count"] >= 2)
THREE_CATEGORY_COUNT = sum(1 for m in APPS if m["category_count"] == 3)
MERCHANT_MATERIAL_TOTAL = sum(m["material_base"] for m in APPS)
MATERIAL_GRAND_TOTAL = MERCHANT_MATERIAL_TOTAL + BATCH_LEVEL_MATERIALS

assert len(APPS) == 20
assert CNT == Counter({"同意入驻":9,"补正后复审":7,"不予通过":4})
assert LEVEL_CNT == Counter({"L2经理复核":10,"L3总监审批":6,"L1标准审批":4})
assert SCOPE_CNT == Counter({"本批提交":8,"暂缓提交":7,"不纳入提交":4,"会签后提交":1})
assert PAY_CNT == Counter({"已足额":11,"部分缴纳":6,"未缴纳":3})
assert CRIT_PASS == {"Q1":17,"Q2":18,"Q3":18,"Q4":17,"Q5":18,"Q6":18}
assert (TOTAL_CRIT,TOTAL_PASS,TOTAL_FAIL,BLOCK_TOTAL,CORR_TOTAL) == (120,106,14,6,8)
assert PASS_COUNT_DIST == Counter({6:9,5:8,4:3})
assert (DEP["required"],DEP["prepaid"],DEP["outstanding"]) == (Decimal("600000.00"),Decimal("390000.00"),Decimal("210000.00"))
assert DEP["required"] - DEP["prepaid"] == DEP["outstanding"]
assert DEP_TIER_CNT == Counter({20000:8,30000:8,50000:4})
assert (MIXED_COUNT,THREE_CATEGORY_COUNT) == (11,1)
assert (MERCHANT_MATERIAL_TOTAL,MATERIAL_GRAND_TOTAL) == (74,78)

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
sheet_table(wb,"批次任务书",f"{ENTITY} · 2026年11月常规月度入驻审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","2026年11月常规月度入驻审批批次；混合类目申请"],["复核基准日","2026-11-30"],["批次关闭目标","2026-12-05"],
 ["对象","20份商家入驻申请；类目、店铺类型和主体类型以附件02为准"],["输出","月度商家入驻审批批次报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"资质审核规则",f"{ENTITY} · 入驻资质六项审核规则",["要件","名称","执行口径"],[list(x) for x in CRITERIA],[12,24,104])
sheet_table(wb,"结论分级提交规则",f"{ENTITY} · 审批结论、分级与提交范围规则",["规则","口径","优先级"],[
 ["阻断优先","任一阻断缺陷成立即不予通过，并进入L3总监审批","1"],
 ["补正次优","无阻断但存在可补正缺陷即补正后复审，复审前暂缓提交","2"],
 ["同意入驻","六项资质全部通过且无阻断/可补正缺陷","3"],
 ["L3总监审批","任一阻断缺陷、应缴保证金≥50000元或经营类目数≥3","分级高优先"],
 ["L2经理复核","非L3且存在可补正缺陷或经营类目数=2","分级中优先"],
 ["L1标准审批","其余单类目、无缺陷申请","默认"],
 ["提交范围","同意入驻且L1/L2为本批提交；同意入驻且L3为会签后提交；补正为暂缓提交；不予通过为不纳入提交","执行"],
],[24,102,14])
wb.save(os.path.join(ATT,"附件01_月度入驻审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"入驻申请清单",f"{ENTITY} · 20份商家入驻申请清单",["申请ID","店铺名称","主营类目","二级类目1","二级类目2","店铺类型","主体类型","申请日期"],
 [[m["id"],m["shop"],m["primary"],m["sec1"],m["sec2"],m["store_type"],m["subject_type"],m["application_date"]] for m in APPS],
 [12,24,16,16,16,12,14,14],{8:"yyyy-mm-dd"},
 ["二级类目为“无”表示未申请该类目；混合类目保证金按附件04标准档位取最高档，不做产业带或个性化系数调整。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 入驻申请字段口径",["字段","说明"],[
 ["主营类目","商家申请的第一经营类目，也是主体准入限制的判定类目"],["二级类目1/2","商家同时申请的其他经营类目；“无”不参与保证金取档"],["店铺类型","旗舰店/专卖店/专营店；用于材料编制与审批沟通，不改变标准档位"],["主体类型","企业/个体工商户；母婴食品类目仅企业主体可准入"],["申请日期","商家提交入驻申请的日期；本批复核基准日统一为2026-11-30"]],[24,104])
wb.save(os.path.join(ATT,"附件02_商家入驻申请清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"资质材料台账",f"{ENTITY} · 入驻资质审核材料台账",["申请ID","执照状态","执照剩余天数","商标权利类型","授权链完整","授权剩余天数","专项资质状态","专项资质剩余天数","法人实名","银行账户核验","账户状态","信用分","严重违规数","司法风险","材料不一致项"],
 [[m["id"],m["license_status"],m["license_days"],m["trademark_status"],m["auth_chain_complete"],m["auth_days"],m["qual_status"],m["qual_days"],m["realname"],m["bank_status"],m["account_status"],m["credit_score"],m["severe_violations"],m["judicial_risk"],m["mismatch_count"]] for m in APPS],
 [12,12,14,16,12,14,16,16,12,14,12,10,12,10,14],{2:INT,3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,12:INT,13:INT,15:INT},
 ["授权链完整：1=完整、0=不完整；司法风险字段为是否存在未结司法风险；材料不一致项为跨材料核验发现的字段冲突数量。"])
sheet_table(wb,"缺陷分级口径",f"{ENTITY} · 资质缺陷分级口径",["要件","可补正缺陷","阻断缺陷"],[
 ["Q1主体资质有效","执照有效但剩余天数不足90天","执照状态异常；或母婴食品类目申请主体不是企业"],
 ["Q2品牌权利有效","无有效权利证明、授权链不完整或授权剩余天数不足90天","本批未设商标伪造类阻断样例；发现伪造时应升级为阻断"],
 ["Q3类目专项资质","资质临期或剩余天数不足60天","专项资质缺失或过期"],
 ["Q4账户实名合规","法人实名未通过或银行账户未核验","账户状态冻结或异常"],
 ["Q5信用风险准入","无","信用分低于70、存在严重违规或存在司法风险"],
 ["Q6材料一致性","不一致项=1","不一致项≥2"],
],[20,64,72])
wb.save(os.path.join(ATT,"附件03_入驻资质审核材料台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"保证金标准档位",f"{ENTITY} · 类目保证金标准档位",["类目","标准保证金","档位说明"],[
 ["母婴食品",50000.00,"高风险食品类目标准档"],["喂养用品",30000.00,"喂养接触类商品标准档"],["洗护用品",30000.00,"洗护类商品标准档"],["婴童服饰",20000.00,"常规服饰类标准档"],["玩具早教",20000.00,"常规玩具类标准档"],["家居寝居",20000.00,"常规家居类标准档"],["无",0.00,"未申请类目占位"],
],[18,18,70],{2:NUM2},["混合类目申请按全部申请类目的最高标准档核定；本批不应用产业带差异化系数、大促临时上浮或个案减免。"])
sheet_table(wb,"商家预缴台账",f"{ENTITY} · 商家保证金预缴台账",["申请ID","主营类目","二级类目1","二级类目2","已预缴金额","预缴凭证号"],
 [[m["id"],m["primary"],m["sec1"],m["sec2"],float(m["prepaid"]),f"YJ-202611-{int(m['id'].split('-')[1]):02d}"] for m in APPS],
 [12,16,16,16,16,20],{5:NUM2},["预缴金额是审批前已入账金额；待缴差额=核定应缴-已预缴，审批通过后随开户付款通知缴纳。"])
sheet_table(wb,"核定勾稽口径",f"{ENTITY} · 保证金核定与勾稽口径",["项目","口径","闭合要求"],[
 ["核定应缴","按主营类目与二级类目逐项映射标准档，取最大值","逐户应缴=标准档重算值"],["待缴差额","核定应缴-已预缴；本批不允许超额预缴","逐户待缴≥0"],["批次勾稽","应缴合计-预缴合计=待缴合计","勾稽差=0.00"],["缴纳状态","已足额/部分缴纳/未缴纳","三类合计=申请总数"]],[20,72,56])
wb.save(os.path.join(ATT,"附件04_类目保证金标准与预缴台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批分级矩阵",f"{ENTITY} · 审批分级矩阵",["审批级别","触发条件","主责岗位","SLA工作日"],[
 ["L1标准审批","六项资质通过、单类目、保证金低于50000元且无补正缺陷","入驻审核专员",2],
 ["L2经理复核","非L3且存在可补正缺陷或经营类目数=2","招商经理",3],
 ["L3总监审批","任一阻断缺陷、保证金≥50000元或经营类目数≥3","招商总监",5],
],[20,84,20,14],{4:INT})
sheet_table(wb,"提交范围矩阵",f"{ENTITY} · 提交范围界定矩阵",["提交范围","适用条件","后续动作"],[
 ["本批提交","同意入驻且审批级别为L1/L2","纳入月度批次系统提交"],
 ["会签后提交","同意入驻但审批级别为L3","总监会签完成后并入批次提交记录"],
 ["暂缓提交","补正后复审","发送补正通知，材料补齐后进入复审"],
 ["不纳入提交","不予通过","归档驳回意见并通知商家"],
],[20,70,64])
sheet_table(wb,"批次材料矩阵",f"{ENTITY} · 批次材料编制矩阵",["材料类型","本批/会签提交","暂缓提交","不纳入提交"],[
 ["入驻审批单",1,0,0],["资质核验表",1,0,0],["保证金核定单",1,0,0],["风险分级意见",1,0,0],["类目准入清单",1,0,0],
 ["补正通知",0,1,0],["补正缺口清单",0,1,0],["复审排期单",0,1,0],["驳回意见书",0,0,1],["证据归档索引",0,0,1],
],[24,18,18,18],{2:INT,3:INT,4:INT},["批次级固定材料为批次封面、审批汇总表、保证金勾稽表、提交范围签批页，各1件。"])
wb.save(os.path.join(ATT,"附件05_审批分级提交范围与材料矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="批次审批总览"
ws.cell(1,1,f"{ENTITY} · 2026年11月常规月度商家入驻审批批次报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"复核基准日",REVIEW_DATE,"yyyy-mm-dd"),(4,"批次关闭目标",BATCH_CLOSE,"yyyy-mm-dd"),(5,"执照最少剩余天数",LICENSE_MIN_DAYS,INT),
 (6,"授权最少剩余天数",AUTH_MIN_DAYS,INT),(7,"专项资质最少剩余天数",QUAL_MIN_DAYS,INT),(8,"信用分准入线",CREDIT_MIN,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["申请总数",("=COUNTA('结论分级提交'!A4:A23)",20),"常规月度混合类目批次"],
 ["资质判定项",("=B12*6",120),"20份申请×6项资质要件"],
 ["资质通过项",("=SUM('资质逐项审核'!AI4:AI23)",TOTAL_PASS),"逐项判定合计"],
 ["资质未通过项",("=SUM('资质逐项审核'!AJ4:AJ23)",TOTAL_FAIL),"阻断与可补正缺陷合计"],
 ["同意入驻",('=COUNTIF(\'结论分级提交\'!H4:H23,"同意入驻")',CNT["同意入驻"]),"审批结论"],
 ["补正后复审",('=COUNTIF(\'结论分级提交\'!H4:H23,"补正后复审")',CNT["补正后复审"]),"审批结论"],
 ["不予通过",('=COUNTIF(\'结论分级提交\'!H4:H23,"不予通过")',CNT["不予通过"]),"审批结论"],
 ["L1标准审批",('=COUNTIF(\'结论分级提交\'!I4:I23,"L1标准审批")',LEVEL_CNT["L1标准审批"]),"审批分级"],
 ["L2经理复核",('=COUNTIF(\'结论分级提交\'!I4:I23,"L2经理复核")',LEVEL_CNT["L2经理复核"]),"审批分级"],
 ["L3总监审批",('=COUNTIF(\'结论分级提交\'!I4:I23,"L3总监审批")',LEVEL_CNT["L3总监审批"]),"审批分级"],
 ["本批提交",('=COUNTIF(\'结论分级提交\'!J4:J23,"本批提交")',SCOPE_CNT["本批提交"]),"提交范围"],
 ["会签后提交",('=COUNTIF(\'结论分级提交\'!J4:J23,"会签后提交")',SCOPE_CNT["会签后提交"]),"提交范围"],
 ["暂缓提交",('=COUNTIF(\'结论分级提交\'!J4:J23,"暂缓提交")',SCOPE_CNT["暂缓提交"]),"提交范围"],
 ["不纳入提交",('=COUNTIF(\'结论分级提交\'!J4:J23,"不纳入提交")',SCOPE_CNT["不纳入提交"]),"提交范围"],
 ["保证金应缴合计",("='保证金核定'!F24",float(DEP["required"])),"标准档位核定"],
 ["保证金预缴合计",("='保证金核定'!G24",float(DEP["prepaid"])),"审批前已入账"],
 ["保证金待缴合计",("='保证金核定'!H24",float(DEP["outstanding"])),"应缴-预缴"],
 ["保证金勾稽差",("=ROUND(B26-B27-B28,2)",0.0),"必须为0.00"],
 ["批次材料总件数",("='批次材料编制'!B38",MATERIAL_GRAND_TOTAL),"商家材料+批次级固定材料"],
 ["混合类目申请数",("=COUNTIF('资质逐项审核'!F4:F23,2)+COUNTIF('资质逐项审核'!F4:F23,3)",MIXED_COUNT),"经营类目数≥2"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (26,27,28,29) and j==2 else INT if j==2 else None)
autowidth(ws,[28,32,62]); wrap_all(ws,1)

# Qualification audit detail
ws=wb.create_sheet("资质逐项审核")
qh=["申请ID","店铺名称","主营类目","二级类目1","二级类目2","经营类目数","店铺类型","主体类型","执照状态","执照剩余天数","商标权利类型","授权链完整","授权剩余天数","专项资质状态","专项资质剩余天数","法人实名","银行账户核验","账户状态","信用分","严重违规数","司法风险","材料不一致项","Q1结果","Q1缺陷级别","Q2结果","Q2缺陷级别","Q3结果","Q3缺陷级别","Q4结果","Q4缺陷级别","Q5结果","Q5缺陷级别","Q6结果","Q6缺陷级别","通过要件数","未通过要件数","阻断缺陷数","可补正缺陷数","资质审核结论"]
ws.cell(1,1,f"{ENTITY} · 20份申请六项资质逐项审核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(APPS,4):
    vals=[
      m["id"],m["shop"],m["primary"],m["sec1"],m["sec2"],
      (f'=3-COUNTIF(C{row}:E{row},"无")',m["category_count"]),
      m["store_type"],m["subject_type"],m["license_status"],m["license_days"],m["trademark_status"],m["auth_chain_complete"],m["auth_days"],
      m["qual_status"],m["qual_days"],m["realname"],m["bank_status"],m["account_status"],m["credit_score"],m["severe_violations"],m["judicial_risk"],m["mismatch_count"],
      (f'=IF(AND(I{row}="有效",J{row}>=\'批次审批总览\'!$B$5,OR(C{row}<>"母婴食品",H{row}="企业")),"通过","未通过")',"通过" if m["criteria"]["Q1"] else "未通过"),
      (f'=IF(W{row}="通过","无",IF(OR(I{row}<>"有效",AND(C{row}="母婴食品",H{row}<>"企业")),"阻断","可补正"))',m["severity"]["Q1"]),
      (f'=IF(AND(K{row}<>"无授权",L{row}=1,M{row}>=\'批次审批总览\'!$B$6),"通过","未通过")',"通过" if m["criteria"]["Q2"] else "未通过"),
      (f'=IF(Y{row}="通过","无","可补正")',m["severity"]["Q2"]),
      (f'=IF(AND(N{row}="有效",O{row}>=\'批次审批总览\'!$B$7),"通过","未通过")',"通过" if m["criteria"]["Q3"] else "未通过"),
      (f'=IF(AA{row}="通过","无",IF(OR(N{row}="缺失",N{row}="过期"),"阻断","可补正"))',m["severity"]["Q3"]),
      (f'=IF(AND(P{row}="通过",Q{row}="已核验",R{row}="正常"),"通过","未通过")',"通过" if m["criteria"]["Q4"] else "未通过"),
      (f'=IF(AC{row}="通过","无",IF(R{row}<>"正常","阻断","可补正"))',m["severity"]["Q4"]),
      (f'=IF(AND(S{row}>=\'批次审批总览\'!$B$8,T{row}=0,U{row}="否"),"通过","未通过")',"通过" if m["criteria"]["Q5"] else "未通过"),
      (f'=IF(AE{row}="通过","无","阻断")',m["severity"]["Q5"]),
      (f'=IF(V{row}=0,"通过","未通过")',"通过" if m["criteria"]["Q6"] else "未通过"),
      (f'=IF(AG{row}="通过","无",IF(V{row}>=2,"阻断","可补正"))',m["severity"]["Q6"]),
      (f'=COUNTIF(W{row}:AH{row},"通过")',m["criteria_pass_count"]),
      (f'=COUNTIF(W{row}:AH{row},"未通过")',m["criteria_fail_count"]),
      (f'=COUNTIF(W{row}:AH{row},"阻断")',m["block_count"]),
      (f'=COUNTIF(W{row}:AH{row},"可补正")',m["correctable_count"]),
      (f'=IF(AK{row}>0,"阻断",IF(AL{row}>0,"补正","通过"))',m["audit_result"]),
    ]
    fmts={6:INT,10:INT,12:INT,13:INT,15:INT,19:INT,20:INT,22:INT,35:INT,36:INT,37:INT,38:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val in [(35,TOTAL_PASS),(36,TOTAL_FAIL),(37,BLOCK_TOTAL),(38,CORR_TOTAL)]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
achecks=[
 ("资质判定项闭合","=AI26+AJ26",TOTAL_CRIT,"=120",TOTAL_CRIT,"通过项+未通过项=120"),
 ("缺陷分级闭合","=AK26+AL26",TOTAL_FAIL,"=AJ26",TOTAL_FAIL,"阻断+可补正=未通过项"),
 ("申请覆盖闭合","=COUNTA(A4:A23)",20,"=20",20,"20份申请全覆盖"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(achecks,29):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,22,14,14,14,12,12,12,12,12,14,12,12,14,14,12,12,12,10,10,10,12,10,12,10,12,10,12,10,12,10,12,10,12,10,10,10,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Deposit assessment
ws=wb.create_sheet("保证金核定")
dh=["申请ID","主营类目","二级类目1","二级类目2","经营类目数","核定应缴保证金","已预缴金额","待缴差额","缴纳状态","标准档位"]
ws.cell(1,1,f"{ENTITY} · 标准档位保证金核定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
def tier_label(amount):
    return "高档" if amount >= Decimal("50000.00") else ("中档" if amount == Decimal("30000.00") else "基础档")
for idx,m in enumerate(APPS):
    row=idx+4; src=idx+4
    dep_formula=f'=MAX(VLOOKUP(B{row},$A$37:$B$43,2,FALSE),VLOOKUP(C{row},$A$37:$B$43,2,FALSE),VLOOKUP(D{row},$A$37:$B$43,2,FALSE))'
    vals=[
      (f"='资质逐项审核'!A{src}",m["id"]),(f"='资质逐项审核'!C{src}",m["primary"]),(f"='资质逐项审核'!D{src}",m["sec1"]),(f"='资质逐项审核'!E{src}",m["sec2"]),
      (f'=3-COUNTIF(B{row}:D{row},"无")',m["category_count"]),
      (dep_formula,float(m["deposit_required"])),float(m["prepaid"]),
      (f'=MAX(F{row}-G{row},0)',float(m["deposit_outstanding"])),
      (f'=IF(G{row}=0,"未缴纳",IF(H{row}=0,"已足额","部分缴纳"))',m["payment_status"]),
      (f'=IF(F{row}>=50000,"高档",IF(F{row}=30000,"中档","基础档"))',tier_label(m["deposit_required"])),
    ]
    fmts={5:INT,6:NUM2,7:NUM2,8:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"合计",bold=True)
for col,val in [(6,float(DEP["required"])),(7,float(DEP["prepaid"])),(8,float(DEP["outstanding"]))]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}23)",val),fmt=NUM2,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
dchecks=[
 ("保证金桥接","=F24-G24",float(DEP["outstanding"]),"=H24",float(DEP["outstanding"]),"应缴合计-预缴合计=待缴合计"),
 ("覆盖申请数","=COUNTA(A4:A23)",20,"=20",20,"20份申请全覆盖"),
 ("缴纳状态闭合",'=COUNTIF(I4:I23,"已足额")+COUNTIF(I4:I23,"部分缴纳")+COUNTIF(I4:I23,"未缴纳")',20,"=20",20,"三类缴纳状态互斥"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(dchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,34,1,"标准档位表",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["类目","标准保证金","档位说明","适用规则"],1): put(ws,36,j,h,bold=True,fill=HDR)
standard_rows=[
 ("母婴食品",50000.00,"高风险食品类目标准档","混合类目取最高档"),("喂养用品",30000.00,"喂养接触类商品标准档","混合类目取最高档"),("洗护用品",30000.00,"洗护类商品标准档","混合类目取最高档"),
 ("婴童服饰",20000.00,"常规服饰类标准档","混合类目取最高档"),("玩具早教",20000.00,"常规玩具类标准档","混合类目取最高档"),("家居寝居",20000.00,"常规家居类标准档","混合类目取最高档"),("无",0.00,"未申请类目占位","不参与取档"),
]
for row,vals in enumerate(standard_rows,37):
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==2 else None)
autowidth(ws,[12,16,16,16,12,18,16,16,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Conclusion, grading and submission scope
ws=wb.create_sheet("结论分级提交")
ch=["申请ID","店铺名称","资质审核结论","阻断缺陷数","可补正缺陷数","核定应缴保证金","经营类目数","审批结论","审批级别","提交范围","主责岗位","SLA工作日","提交截止日","审批意见","材料编制基数"]
ws.cell(1,1,f"{ENTITY} · 审批结论、分级与提交范围判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(APPS):
    row=idx+4; src=idx+4
    vals=[
      (f"='资质逐项审核'!A{src}",m["id"]),(f"='资质逐项审核'!B{src}",m["shop"]),(f"='资质逐项审核'!AM{src}",m["audit_result"]),
      (f"='资质逐项审核'!AK{src}",m["block_count"]),(f"='资质逐项审核'!AL{src}",m["correctable_count"]),(f"='保证金核定'!F{src}",float(m["deposit_required"])),(f"='资质逐项审核'!F{src}",m["category_count"]),
      (f'=IF(D{row}>0,"不予通过",IF(E{row}>0,"补正后复审","同意入驻"))',m["conclusion"]),
      (f'=IF(OR(D{row}>0,F{row}>=50000,G{row}>=3),"L3总监审批",IF(OR(E{row}>0,G{row}=2),"L2经理复核","L1标准审批"))',m["approval_level"]),
      (f'=IF(H{row}="不予通过","不纳入提交",IF(H{row}="补正后复审","暂缓提交",IF(I{row}="L3总监审批","会签后提交","本批提交")))',m["submission_scope"]),
      (f'=IF(I{row}="L3总监审批","招商总监",IF(I{row}="L2经理复核","招商经理","入驻审核专员"))',m["owner"]),
      (f'=IF(I{row}="L3总监审批",5,IF(I{row}="L2经理复核",3,2))',m["sla_days"]),
      (f"='批次审批总览'!$B$3+L{row}",to_excel(m["due_date"])),
      (f'=IF(H{row}="同意入驻","资质通过，完成保证金核定后提交",IF(H{row}="补正后复审","列明补正缺口，复审前暂缓提交","存在阻断缺陷，本批不予通过"))',
       "资质通过，完成保证金核定后提交" if m["conclusion"]=="同意入驻" else ("列明补正缺口，复审前暂缓提交" if m["conclusion"]=="补正后复审" else "存在阻断缺陷，本批不予通过")),
      (f'=IF(OR(J{row}="本批提交",J{row}="会签后提交"),5,IF(J{row}="暂缓提交",3,2))',m["material_base"]),
    ]
    fmts={4:INT,5:INT,6:NUM2,7:INT,12:INT,13:"yyyy-mm-dd",15:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
cchecks=[
 ("申请覆盖","=COUNTA(A4:A23)",20,"=20",20,"20份申请均完成结论、分级和范围判定"),
 ("结论闭合",'=COUNTIF(H4:H23,"同意入驻")+COUNTIF(H4:H23,"补正后复审")+COUNTIF(H4:H23,"不予通过")',20,"=20",20,"三类审批结论互斥"),
 ("分级闭合",'=COUNTIF(I4:I23,"L1标准审批")+COUNTIF(I4:I23,"L2经理复核")+COUNTIF(I4:I23,"L3总监审批")',20,"=20",20,"三级审批路由互斥"),
 ("范围闭合",'=COUNTIF(J4:J23,"本批提交")+COUNTIF(J4:J23,"会签后提交")+COUNTIF(J4:J23,"暂缓提交")+COUNTIF(J4:J23,"不纳入提交")',20,"=20",20,"四类提交范围互斥"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,22,14,12,12,16,12,14,16,16,16,12,14,46,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Batch material compilation
ws=wb.create_sheet("批次材料编制")
mh=["申请ID","提交范围","材料编制基数","入驻审批单","资质核验表","保证金核定单","风险分级意见","类目准入清单","补正通知","补正缺口清单","复审排期单","驳回意见书","证据归档索引","材料合计","差异","闭合结果"]
ws.cell(1,1,f"{ENTITY} · 批次材料编制与闭合").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(APPS):
    row=idx+4; src=idx+4
    passdoc=f'=IF(OR(B{row}="本批提交",B{row}="会签后提交"),1,0)'
    corrdoc=f'=IF(B{row}="暂缓提交",1,0)'
    rejdoc=f'=IF(B{row}="不纳入提交",1,0)'
    passflag=1 if m["submission_scope"] in ("本批提交","会签后提交") else 0
    corrflag=1 if m["submission_scope"]=="暂缓提交" else 0
    rejflag=1 if m["submission_scope"]=="不纳入提交" else 0
    vals=[
      (f"='结论分级提交'!A{src}",m["id"]),(f"='结论分级提交'!J{src}",m["submission_scope"]),(f"='结论分级提交'!O{src}",m["material_base"]),
      (passdoc,passflag),(passdoc,passflag),(passdoc,passflag),(passdoc,passflag),(passdoc,passflag),
      (corrdoc,corrflag),(corrdoc,corrflag),(corrdoc,corrflag),(rejdoc,rejflag),(rejdoc,rejflag),
      (f'=SUM(D{row}:M{row})',m["material_base"]),(f'=N{row}-C{row}',0),(f'=IF(O{row}=0,"闭合","异常")',"闭合"),
    ]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in range(3,16) else None)
put(ws,24,1,"商家材料合计",bold=True)
for col in range(3,15):
    L=get_column_letter(col)
    exp=sum((m["material_base"] if col==3 else (1 if (m["submission_scope"] in ("本批提交","会签后提交") and 4<=col<=8) or (m["submission_scope"]=="暂缓提交" and 9<=col<=11) or (m["submission_scope"]=="不纳入提交" and 12<=col<=13) else 0) if col<14 else m["material_base"]) for m in APPS)
    put(ws,24,col,(f"=SUM({L}4:{L}23)",exp),fmt=INT,bold=True)
put(ws,24,15,("=SUM(O4:O23)",0),fmt=INT,bold=True)
put(ws,27,1,"批次级固定材料",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["材料名称","编制要求","件数","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,name in enumerate(["批次封面","审批汇总表","保证金勾稽表","提交范围签批页"],29):
    put(ws,row,1,name); put(ws,row,2,"每批固定编制"); put(ws,row,3,1,fmt=INT); put(ws,row,4,"批次级材料")
put(ws,33,1,"批次级合计",bold=True); put(ws,33,3,("=SUM(C29:C32)",BATCH_LEVEL_MATERIALS),fmt=INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,35,j,h,bold=True,fill=HDR)
mchecks=[
 ("商家材料基数闭合","=SUM(C4:C23)",MERCHANT_MATERIAL_TOTAL,"=SUM(N4:N23)",MERCHANT_MATERIAL_TOTAL,"提交/补正/驳回材料按范围映射"),
 ("批次级材料闭合","=C33",BATCH_LEVEL_MATERIALS,"=4",BATCH_LEVEL_MATERIALS,"封面、汇总表、勾稽表、签批页各1件"),
 ("材料总件数闭合","=N24+C33",MATERIAL_GRAND_TOTAL,"=78",MATERIAL_GRAND_TOTAL,"商家材料74件+批次级材料4件"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(mchecks,36):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,16,12,12,12,14,14,14,12,14,12,12,14,12,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Statistics and reconciliation
ws=wb.create_sheet("统计勾稽")
ws.cell(1,1,f"{ENTITY} · 审批批次统计与勾稽").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["审批结论","数量","占比","申请ID","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(m["id"] for m in APPS if m["conclusion"]==s) for s in RESULT_ORDER}
for row,s in enumerate(RESULT_ORDER,4):
    vals=[s,(f'=COUNTIF(\'结论分级提交\'!$H$4:$H$23,A{row})',CNT[s]),(f'=B{row}/20',CNT[s]/20),ids_by_result[s],"互斥结论"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,7,1,"合计",bold=True); put(ws,7,2,("=SUM(B4:B6)",20),fmt=INT,bold=True); put(ws,7,3,("=SUM(C4:C6)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["审批级别","数量","占比","申请ID","主责岗位"],1): put(ws,10,j,h,bold=True,fill=HDR)
ids_by_level={s:"、".join(m["id"] for m in APPS if m["approval_level"]==s) for s in LEVEL_ORDER}
for row,s in enumerate(LEVEL_ORDER,11):
    vals=[s,(f'=COUNTIF(\'结论分级提交\'!$I$4:$I$23,A{row})',LEVEL_CNT[s]),(f'=B{row}/20',LEVEL_CNT[s]/20),ids_by_level[s],OWNER[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,14,1,"合计",bold=True); put(ws,14,2,("=SUM(B11:B13)",20),fmt=INT,bold=True); put(ws,14,3,("=SUM(C11:C13)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["提交范围","数量","占比","申请ID","后续动作"],1): put(ws,17,j,h,bold=True,fill=HDR)
ids_by_scope={s:"、".join(m["id"] for m in APPS if m["submission_scope"]==s) for s in SCOPE_ORDER}
for row,s in enumerate(SCOPE_ORDER,18):
    vals=[s,(f'=COUNTIF(\'结论分级提交\'!$J$4:$J$23,A{row})',SCOPE_CNT[s]),(f'=B{row}/20',SCOPE_CNT[s]/20),ids_by_scope[s],NEXT_ACTION[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,22,1,"合计",bold=True); put(ws,22,2,("=SUM(B18:B21)",20),fmt=INT,bold=True); put(ws,22,3,("=SUM(C18:C21)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["要件","名称","通过数","未通过数","通过率","未通过申请"],1): put(ws,25,j,h,bold=True,fill=HDR)
crit_col={"Q1":"W","Q2":"Y","Q3":"AA","Q4":"AC","Q5":"AE","Q6":"AG"}
crit_fail_ids={k:"、".join(m["id"] for m in APPS if not m["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
for row,(cid,name,desc) in enumerate(CRITERIA,26):
    vals=[cid,name,(f'=COUNTIF(\'资质逐项审核\'!${crit_col[cid]}$4:${crit_col[cid]}$23,"通过")',CRIT_PASS[cid]),(f'=20-C{row}',CRIT_FAIL[cid]),(f'=C{row}/20',CRIT_PASS[cid]/20),crit_fail_ids[cid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,32,1,"合计",bold=True); put(ws,32,2,"六项资质判定",bold=True); put(ws,32,3,("=SUM(C26:C31)",TOTAL_PASS),fmt=INT,bold=True); put(ws,32,4,("=SUM(D26:D31)",TOTAL_FAIL),fmt=INT,bold=True); put(ws,32,5,("=C32/120",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
for j,h in enumerate(["缴纳状态","数量","占比","申请ID","说明"],1): put(ws,35,j,h,bold=True,fill=HDR)
ids_by_pay={s:"、".join(m["id"] for m in APPS if m["payment_status"]==s) for s in PAY_ORDER}
for row,s in enumerate(PAY_ORDER,36):
    vals=[s,(f'=COUNTIF(\'保证金核定\'!$I$4:$I$23,A{row})',PAY_CNT[s]),(f'=B{row}/20',PAY_CNT[s]/20),ids_by_pay[s],"缴纳状态不构成审批通过前置条件"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,39,1,"合计",bold=True); put(ws,39,2,("=SUM(B36:B38)",20),fmt=INT,bold=True); put(ws,39,3,("=SUM(C36:C38)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
closure_rows=[
 ("申请总数","=COUNTA('结论分级提交'!A4:A23)",20,"=20",20,"20份申请全覆盖"),
 ("结论分布闭合","=SUM(B4:B6)",20,"=20",20,"三类结论互斥"),
 ("审批级别闭合","=SUM(B11:B13)",20,"=20",20,"三级路由互斥"),
 ("提交范围闭合","=SUM(B18:B21)",20,"=20",20,"四类提交范围互斥"),
 ("资质判定闭合","=C32+D32",TOTAL_CRIT,"=120",TOTAL_CRIT,"通过+未通过=120"),
 ("要件通过交叉闭合","=SUM('资质逐项审核'!AI4:AI23)",TOTAL_PASS,"=C32",TOTAL_PASS,"逐项审核表=统计表"),
 ("保证金桥接","='保证金核定'!F24-'保证金核定'!G24",float(DEP["outstanding"]),"='保证金核定'!H24",float(DEP["outstanding"]),"应缴-预缴=待缴"),
 ("材料总件数闭合","='批次材料编制'!B38",MATERIAL_GRAND_TOTAL,"=78",MATERIAL_GRAND_TOTAL,"商家材料+批次级材料"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,43):
    fmt=NUM2 if name=="保证金桥接" else INT
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=fmt); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
for j,h in enumerate(["保证金档位","申请数","应缴合计","预缴合计","待缴合计","档位勾稽差"],1): put(ws,53,j,h,bold=True,fill=HDR)
for row,tier in enumerate([20000,30000,50000],54):
    vals=[tier,(f'=COUNTIF(\'保证金核定\'!$F$4:$F$23,A{row})',DEP_TIER_CNT[tier]),(f'=SUMIF(\'保证金核定\'!$F$4:$F$23,A{row},\'保证金核定\'!$F$4:$F$23)',float(DEP_TIER_REQUIRED[tier])),
          (f'=SUMIF(\'保证金核定\'!$F$4:$F$23,A{row},\'保证金核定\'!$G$4:$G$23)',float(DEP_TIER_PREPAID[tier])),(f'=SUMIF(\'保证金核定\'!$F$4:$F$23,A{row},\'保证金核定\'!$H$4:$H$23)',float(DEP_TIER_OUTSTANDING[tier])),
          (f'=ROUND(C{row}-D{row}-E{row},2)',0.0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4,5,6) else INT)
put(ws,57,1,"合计",bold=True); put(ws,57,2,("=SUM(B54:B56)",20),fmt=INT,bold=True); put(ws,57,3,("=SUM(C54:C56)",float(DEP["required"])),fmt=NUM2,bold=True); put(ws,57,4,("=SUM(D54:D56)",float(DEP["prepaid"])),fmt=NUM2,bold=True); put(ws,57,5,("=SUM(E54:E56)",float(DEP["outstanding"])),fmt=NUM2,bold=True); put(ws,57,6,("=ROUND(C57-D57-E57,2)",0.0),fmt=NUM2,bold=True)
autowidth(ws,[20,14,14,58,42,64]); wrap_all(ws,1)

# Approval submission queue
ws=wb.create_sheet("审批提交队列")
uh=["申请ID","店铺名称","审批结论","审批级别","提交范围","主责岗位","SLA工作日","提交截止日","保证金待缴","缴纳状态","材料件数","优先级","后续动作","提交标记"]
ws.cell(1,1,f"{ENTITY} · 入驻审批提交执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(uh))
for j,h in enumerate(uh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(APPS):
    row=idx+4; src=idx+4
    vals=[
      (f"='结论分级提交'!A{src}",m["id"]),(f"='结论分级提交'!B{src}",m["shop"]),(f"='结论分级提交'!H{src}",m["conclusion"]),(f"='结论分级提交'!I{src}",m["approval_level"]),(f"='结论分级提交'!J{src}",m["submission_scope"]),
      (f"='结论分级提交'!K{src}",m["owner"]),(f"='结论分级提交'!L{src}",m["sla_days"]),(f"='结论分级提交'!M{src}",to_excel(m["due_date"])),(f"='保证金核定'!H{src}",float(m["deposit_outstanding"])),(f"='保证金核定'!I{src}",m["payment_status"]),
      (f"='批次材料编制'!N{src}",m["material_base"]),(f'=IF(D{row}="L3总监审批",1,IF(D{row}="L2经理复核",2,3))',m["priority"]),
      (f'=IF(E{row}="本批提交","按批次清单提交入驻审批",IF(E{row}="会签后提交","完成总监会签后提交",IF(E{row}="暂缓提交","发送补正通知并排期复审","归档驳回意见并通知商家")))',m["next_action"]),
      (f'=IF(OR(E{row}="本批提交",E{row}="会签后提交"),1,0)',1 if m["submission_scope"] in ("本批提交","会签后提交") else 0),
    ]
    fmts={7:INT,8:"yyyy-mm-dd",9:NUM2,11:INT,12:INT,14:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,27,1,"队列闭合",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["提交范围","数量","占比","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,s in enumerate(SCOPE_ORDER,29):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($E$4:$E$23,A{row})',SCOPE_CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/20',SCOPE_CNT[s]/20),fmt=PCT6); put(ws,row,4,NEXT_ACTION[s])
put(ws,33,1,"合计",bold=True); put(ws,33,2,("=SUM(B29:B32)",20),fmt=INT,bold=True); put(ws,33,3,("=SUM(C29:C32)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,14,16,16,16,12,14,14,12,10,10,46,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Audit notes and source snapshots
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:W1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("批次定位","2026年11月常规月度批次；混合类目商家；保证金只执行标准档位"),
 ("资质优先级","阻断缺陷优先于可补正缺陷；任一阻断即不予通过"),
 ("保证金","混合类目按全部申请类目标准档取最高档；不使用产业带差异化系数、大促上浮或个案减免"),
 ("审批分级","L3=阻断/保证金≥50000/类目数≥3；L2=非L3且补正或类目数=2；其余L1"),
 ("提交范围","同意入驻且L1/L2本批提交；同意入驻且L3会签后提交；补正暂缓；不予通过不纳入"),
 ("材料编制","提交类5件/户，补正类3件/户，驳回类2件/户，批次级固定材料4件"),
 ("精度","金额Decimal+ROUND_HALF_UP保留2位；百分比格式0.000000%"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"申请与资质源数据快照（附件02/03/04合并只读镜像）").font=TF; ws.merge_cells("A14:W14")
snap_headers=["申请ID","店铺名称","主营类目","二级类目1","二级类目2","店铺类型","主体类型","申请日期","执照状态","执照剩余天数","商标权利类型","授权链完整","授权剩余天数","专项资质状态","专项资质剩余天数","法人实名","银行账户核验","账户状态","信用分","严重违规数","司法风险","材料不一致项","已预缴保证金"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,m in enumerate(APPS,17):
    vals=[m["id"],m["shop"],m["primary"],m["sec1"],m["sec2"],m["store_type"],m["subject_type"],m["application_date"],m["license_status"],m["license_days"],m["trademark_status"],m["auth_chain_complete"],m["auth_days"],m["qual_status"],m["qual_days"],m["realname"],m["bank_status"],m["account_status"],m["credit_score"],m["severe_violations"],m["judicial_risk"],m["mismatch_count"],float(m["prepaid"])]
    fmts={8:"yyyy-mm-dd",10:INT,12:INT,13:INT,15:INT,19:INT,20:INT,22:INT,23:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(39,1,"保证金标准快照").font=TF; ws.merge_cells("A39:C39")
for j,h in enumerate(["类目","标准保证金","说明"],1): put(ws,40,j,h,bold=True,fill=HDR)
for row,(cat,amt) in enumerate(CATEGORY_DEPOSIT.items(),41):
    vals=[cat,float(amt),"未申请类目占位" if cat=="无" else "标准档位"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==2 else None)
autowidth(ws,[22,24,16,14,14,12,14,14,12,14,14,12,14,14,14,12,14,12,10,12,10,14,16]); wrap_all(ws,1)

# Save and independent readback validation.
name="月度商家入驻审批批次报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["结论分级提交"]
for idx,m in enumerate(APPS,4):
    block=detail.cell(idx,4).value
    corr=detail.cell(idx,5).value
    depv=detail.cell(idx,6).value
    catn=detail.cell(idx,7).value
    expected_conclusion="不予通过" if block>0 else "补正后复审" if corr>0 else "同意入驻"
    expected_level="L3总监审批" if (block>0 or depv>=50000 or catn>=3) else "L2经理复核" if (corr>0 or catn==2) else "L1标准审批"
    expected_scope="不纳入提交" if expected_conclusion=="不予通过" else "暂缓提交" if expected_conclusion=="补正后复审" else "会签后提交" if expected_level=="L3总监审批" else "本批提交"
    assert expected_conclusion == detail.cell(idx,8).value,(idx,expected_conclusion,detail.cell(idx,8).value)
    assert expected_level == detail.cell(idx,9).value,(idx,expected_level,detail.cell(idx,9).value)
    assert expected_scope == detail.cell(idx,10).value,(idx,expected_scope,detail.cell(idx,10).value)
assert sum(wv["统计勾稽"].cell(r,3).value for r in range(26,32)) == TOTAL_PASS
assert all(wv["统计勾稽"].cell(r,4).value == 0 for r in range(43,51))
assert wv["统计勾稽"]["F57"].value == 0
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
ids_text={s:"、".join(m["id"] for m in APPS if m["conclusion"]==s) for s in RESULT_ORDER}
level_ids={s:"、".join(m["id"] for m in APPS if m["approval_level"]==s) for s in LEVEL_ORDER}
scope_ids={s:"、".join(m["id"] for m in APPS if m["submission_scope"]==s) for s in SCOPE_ORDER}
pay_ids={s:"、".join(m["id"] for m in APPS if m["payment_status"]==s) for s in PAY_ORDER}
crit_ids={k:"、".join(m["id"] for m in APPS if not m["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(APPS))) for s in RESULT_ORDER}
LEVEL_PCT={s:pct6(D(LEVEL_CNT[s])/D(len(APPS))) for s in LEVEL_ORDER}
SCOPE_PCT={s:pct6(D(SCOPE_CNT[s])/D(len(APPS))) for s in SCOPE_ORDER}
CRIT_PCT={k:pct6(D(CRIT_PASS[k])/D(len(APPS))) for k,_n,_d in CRITERIA}
TODAY=date.today().isoformat()

stats_core={
 "application_total":len(APPS),"criterion_count":len(CRITERIA),"criterion_evaluations":TOTAL_CRIT,
 "criterion_pass_total":TOTAL_PASS,"criterion_fail_total":TOTAL_FAIL,
 "blocking_defect_total":BLOCK_TOTAL,"correctable_defect_total":CORR_TOTAL,
 "conclusion_counts":{s:CNT[s] for s in RESULT_ORDER},"conclusion_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},"conclusion_pct6":RESULT_PCT,
 "approval_level_counts":{s:LEVEL_CNT[s] for s in LEVEL_ORDER},"approval_level_ids":{s:level_ids[s].split("、") if level_ids[s] else [] for s in LEVEL_ORDER},"approval_level_pct6":LEVEL_PCT,
 "submission_scope_counts":{s:SCOPE_CNT[s] for s in SCOPE_ORDER},"submission_scope_ids":{s:scope_ids[s].split("、") if scope_ids[s] else [] for s in SCOPE_ORDER},"submission_scope_pct6":SCOPE_PCT,
 "criteria_pass_counts":CRIT_PASS,"criteria_fail_counts":CRIT_FAIL,"criteria_pass_pct6":CRIT_PCT,"criteria_fail_ids":crit_ids,
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "deposit_required_total":float(DEP["required"]),"deposit_prepaid_total":float(DEP["prepaid"]),"deposit_outstanding_total":float(DEP["outstanding"]),
 "deposit_tier_counts":{str(k):DEP_TIER_CNT[k] for k in sorted(DEP_TIER_CNT)},"deposit_tier_required":{str(k):float(v) for k,v in DEP_TIER_REQUIRED.items()},
 "deposit_tier_prepaid":{str(k):float(v) for k,v in DEP_TIER_PREPAID.items()},"deposit_tier_outstanding":{str(k):float(v) for k,v in DEP_TIER_OUTSTANDING.items()},
 "payment_status_counts":{s:PAY_CNT[s] for s in PAY_ORDER},"payment_status_ids":{s:pay_ids[s].split("、") if pay_ids[s] else [] for s in PAY_ORDER},
 "mixed_category_applications":MIXED_COUNT,"three_category_applications":THREE_CATEGORY_COUNT,
 "merchant_material_total":MERCHANT_MATERIAL_TOTAL,"batch_level_materials":BATCH_LEVEL_MATERIALS,"material_grand_total":MATERIAL_GRAND_TOTAL,
}
CLOSURE_DIFFS={
 "application_count":sum(CNT.values())-len(APPS),
 "approval_level_count":sum(LEVEL_CNT.values())-len(APPS),
 "submission_scope_count":sum(SCOPE_CNT.values())-len(APPS),
 "criterion_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "criterion_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "defect_severity":(BLOCK_TOTAL+CORR_TOTAL)-TOTAL_FAIL,
 "deposit_bridge":float(DEP["required"]-DEP["prepaid"]-DEP["outstanding"]),
 "payment_status_count":sum(PAY_CNT.values())-len(APPS),
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-len(APPS),
 "material_merchant_total":sum(m["material_base"] for m in APPS)-MERCHANT_MATERIAL_TOTAL,
 "material_grand_total":MERCHANT_MATERIAL_TOTAL+BATCH_LEVEL_MATERIALS-MATERIAL_GRAND_TOTAL,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="平台招商工作流是「平台招商与商家增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商线索评估、入驻申请受理、资质审核、保证金核定、审批分级到开户付款提交的全链路质量门禁。"
roles="招商专员、招商经理、入驻审核专员、平台运营经理、BD经理、招商总监"
ability_options="入驻资质审核 ||| 保证金核定 ||| 审批结论判定 ||| 审批分级 ||| 提交范围界定 ||| 批次材料编制 [6/6]"

prompt=f"""你是{ENTITY}入驻审核专员。2026-11-30为2026年11月常规月度入驻审批批次复核基准日，需对20份混合类目商家入驻申请完成资质审核、保证金核定、审批结论判定、审批分级、提交范围界定与批次材料编制，输出《月度商家入驻审批批次报告.xlsx》，供招商经理复核、招商总监会签、系统批次提交与补正/驳回通知使用。

现提供：附件01月度入驻审批任务书与规则；附件02商家入驻申请清单（20份，含主营/二级类目、店铺类型、主体类型、申请日期）；附件03入驻资质审核材料台账（执照、商标授权、类目专项资质、实名账户、信用风险与一致性字段）；附件04类目保证金标准与预缴台账；附件05审批分级提交范围与材料矩阵。

请完成：①按Q1~Q6逐项审核入驻资质：主体资质、品牌权利、类目专项资质、账户实名、信用风险、材料一致性，区分阻断缺陷与可补正缺陷；②按标准档位核定保证金，混合类目取全部申请类目的最高标准档，不得使用产业带差异化系数或个案减免，并完成应缴、预缴、待缴勾稽；③判定审批结论：任一阻断缺陷为不予通过，无阻断但有可补正缺陷为补正后复审，六项全部通过为同意入驻；④按矩阵确定L1标准审批、L2经理复核、L3总监审批；⑤界定本批提交、会签后提交、暂缓提交、不纳入提交四类范围；⑥编制逐户材料与批次级固定材料，输出执行队列、主责岗位、SLA、提交截止日，并完成所有计数、保证金与材料勾稽。

注意：本题是常规月度混合类目批次，不是产业带集中批次；保证金只执行标准档位。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20份×6项=120项资质判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《月度商家入驻审批批次报告》目标结论
（{ENTITY} · 2026年11月常规月度批次 · 复核基准日2026-11-30）

一、总体结论
20份混合类目入驻申请完成6项资质共120项审核，通过106项、未通过14项；其中阻断缺陷6项、可补正缺陷8项。审批结论为同意入驻9份、补正后复审7份、不予通过4份，占比分别为45.000000%、35.000000%、20.000000%。同意入驻为{ids_text["同意入驻"]}；补正后复审为{ids_text["补正后复审"]}；不予通过为{ids_text["不予通过"]}。

二、入驻资质审核
Q1主体资质通过17份，未通过A-13/A-17/A-19；Q2品牌权利通过18份，未通过A-03/A-16；Q3类目专项资质通过18份，未通过A-05/A-10；Q4账户实名通过17份，未通过A-09/A-17/A-18；Q5信用风险通过18份，未通过A-14/A-19；Q6材料一致性通过18份，未通过A-15/A-18。六项通过率分别为85.000000%、90.000000%、90.000000%、85.000000%、90.000000%、90.000000%。A-10缺失专项资质，A-14存在司法风险，A-18账户冻结且材料不一致2项，A-19为个体工商户申请母婴食品且存在严重违规/低信用，均构成阻断。

三、保证金核定
本批执行标准档位：母婴食品50000.00元，喂养用品/洗护用品30000.00元，婴童服饰/玩具早教/家居寝居20000.00元；混合类目取最高档。20份申请核定应缴合计600000.00元，已预缴390000.00元，待缴210000.00元，应缴-预缴-待缴勾稽差0.00元。档位分布为20000元8份、30000元8份、50000元4份；缴纳状态为已足额11份、部分缴纳6份、未缴纳3份。A-07虽需总监会签，但其保证金核定仍为母婴食品标准档50000.00元，不做个性化上浮。

四、审批分级与提交范围
审批级别为L1标准审批4份、L2经理复核10份、L3总监审批6份。L1为{level_ids["L1标准审批"]}；L2为{level_ids["L2经理复核"]}；L3为{level_ids["L3总监审批"]}。提交范围为本批提交8份、会签后提交1份、暂缓提交7份、不纳入提交4份。A-07同意入驻但因保证金达到50000.00元进入L3，总监会签后提交；A-15虽只是补正，但因经营类目数为3进入L3复核；四份不予通过申请均不纳入本次提交。

五、批次材料编制
提交类申请9份，每份编制入驻审批单、资质核验表、保证金核定单、风险分级意见、类目准入清单5件，共45件；暂缓提交7份，每份编制补正通知、补正缺口清单、复审排期单3件，共21件；不纳入提交4份，每份编制驳回意见书、证据归档索引2件，共8件。商家级材料合计74件，另有批次封面、审批汇总表、保证金勾稽表、提交范围签批页各1件，批次材料总件数78件。

六、交付要求
交付物须保留20份申请逐项资质、缺陷级别、保证金档位、审批结论、审批级别、提交范围、材料件数、主责岗位、SLA和截止日。校验表须闭合20份申请、120项资质判定、三类结论、三级审批、四类提交范围、三类缴纳状态、保证金600000.00/390000.00/210000.00元桥接和78件材料，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以2026-11-30为复核基准日，按附件01确认六项资质、阻断/可补正缺陷、审批分级和提交范围优先级。",
 "审核入驻资质：逐户核对执照、商标授权、专项资质、实名账户、信用风险和材料一致性，形成Q1~Q6结果及缺陷级别。",
 "核定标准保证金：按附件04把主营类目和二级类目映射到标准档，混合类目取最高档，计算应缴、预缴、待缴并做桥接。",
 "判定审批结论：先排除阻断缺陷，再识别可补正缺陷，分别落入不予通过、补正后复审或同意入驻。",
 "执行分级与范围界定：按保证金、类目数和缺陷级别路由L1/L2/L3，进而界定本批提交、会签后提交、暂缓提交、不纳入提交。",
 "编制批次材料并闭合：按提交范围生成逐户材料、批次级固定材料和执行队列，复核申请数、资质项、结论、级别、范围、缴纳状态、保证金和材料总件数勾稽差均为0。",
]

rubrics=[
 ["入驻资质逐项审核完整且缺陷分级正确","20份申请均须完成Q1~Q6判定，共120项；通过106项、未通过14项；阻断缺陷6项、可补正缺陷8项；不得用总分替代逐项审核","入驻审批是多门禁质量控制，逐项结果和缺陷级别决定补正、驳回与审批路由","附件01资质审核规则、附件03资质材料台账、交付物资质逐项审核/统计勾稽","Q1~Q6通过数为17/18/18/17/18/18，合计106；判定项120，容差±0","允许调整列顺序，但每户每项结果、缺陷级别和证据字段必须可追溯","只给通过/不通过名单、不区分阻断与可补正，或漏审任一要件——资质审核失败"],
 ["保证金标准档位核定正确","母婴食品50000.00元、喂养/洗护30000.00元、服饰/玩具/家居20000.00元；混合类目取最高档；应缴合计600000.00元","标准档位是常规月度批次与产业带差异化批次的核心区隔，必须按类目映射而非个案议价","附件04保证金标准档位、交付物保证金核定/统计勾稽","20000元8份、30000元8份、50000元4份；应缴600000.00元，金额容差±0.01","允许增加类目明细说明，但不得引入产业带系数、大促上浮或个案减免","按主营类目单档忽略更高二级类目，或把本题写成差异化保证金核定——保证金规则错误"],
 ["保证金预缴与待缴勾稽正确","已预缴390000.00元、待缴210000.00元；应缴-预缴-待缴=0.00；缴纳状态为已足额11份、部分缴纳6份、未缴纳3份","保证金勾稽决定后续开户付款通知金额，分项不闭合会造成财务催收错误","附件04商家预缴台账、交付物保证金核定/统计勾稽","应缴600000.00-预缴390000.00=待缴210000.00；勾稽差0.00，容差±0.00","缴纳状态可不作为审批通过前置条件，但必须完整统计并纳入队列","只给应缴总额、不核对预缴和待缴，或勾稽差非零——财务闭合失败"],
 ["审批结论判定规则正确","同意入驻9份、补正后复审7份、不予通过4份；任一阻断缺陷即不予通过，无阻断但有可补正缺陷即补正后复审","结论判定必须先按缺陷严重度排序，不能用分数平均或人工偏好替代规则","附件01结论规则、附件03缺陷分级口径、交付物结论分级提交/统计勾稽","同意={}；补正={}；不予={}；三类合计20，容差±0".format(ids_text["同意入驻"],ids_text["补正后复审"],ids_text["不予通过"]),"允许列示复审建议，但最终三类结论必须互斥并符合阻断优先","先判同意再附带风险提示、漏判A-10/A-14/A-18/A-19阻断，或把补正户纳入提交——结论错误"],
 ["审批分级路由正确","L1标准审批4份、L2经理复核10份、L3总监审批6份；L3触发条件为阻断、保证金≥50000元或类目数≥3","审批分级决定主责岗位、SLA和会签链，不能只看最终结论","附件05审批分级矩阵、交付物结论分级提交/审批提交队列","L1={}；L2={}；L3={}；合计20，容差±0".format(level_ids["L1标准审批"],level_ids["L2经理复核"],level_ids["L3总监审批"]),"允许补充风控标签，但L1/L2/L3必须按附件矩阵互斥判定","把同意入驻全部判L1、忽略A-07的50000元高档保证金或A-15三类目——分级错误"],
 ["提交范围界定正确","本批提交8份、会签后提交1份、暂缓提交7份、不纳入提交4份；A-07为唯一会签后提交","提交范围把审批结论转化为批次操作边界，防止未会签或补正商家误入系统提交","附件05提交范围矩阵、交付物结论分级提交/审批提交队列","本批={}；会签={}；暂缓={}；不纳入={}；合计20".format(scope_ids["本批提交"],scope_ids["会签后提交"],scope_ids["暂缓提交"],scope_ids["不纳入提交"]),"允许把会签后提交列为批次内子通道，但必须与普通本批提交区分","只按结论二分提交/不提交、漏掉会签后提交或把补正申请纳入本批——范围错误"],
 ["批次材料编制完整且计数闭合","提交类9份×5件=45件、补正类7份×3件=21件、驳回类4份×2件=8件；商家级材料74件，批次级固定材料4件，总件数78件","批次材料是审批提交包的实体边界，件数映射错误会导致漏交或错交","附件05批次材料矩阵、交付物批次材料编制","材料总件数78；商家材料74+批次级4，闭合差0，容差±0","允许调整材料命名顺序，但每类材料的适用对象和件数必须符合矩阵","只写‘整理材料’、不区分提交/补正/驳回材料，或总件数无法复算——材料编制失败"],
 ["混合类目与边界案例处理正确","混合类目申请11份，其中三类目1份；A-07标准高档且会签、A-15三类目进L3、A-19个体工商户申请母婴食品构成阻断","混合类目影响保证金最高档与审批级别，主体限制和边界缺陷影响阻断判定","附件02申请清单、附件03缺陷口径、交付物资质逐项审核/结论分级提交","经营类目数≥2为11份；三类目为A-15；A-19阻断缺陷2项，容差±0","允许用表格或矩阵呈现边界案例，但必须保留类目组合和主体类型证据","把二级类目当噪声、忽略母婴食品主体限制或不区分常规批次与产业带批次——场景理解错误"],
 ["统计闭合、舍入与公式缓存正确","结论9/7/4、分级4/10/6、范围8/1/7/4、缴纳11/6/3均合计20；120项资质、保证金桥接和78件材料闭合；金额两位、百分比6位","审批底稿必须可审计复算，统计闭合和OOXML缓存决定交付物能否直接验收","交付物统计勾稽、保证金核定、批次材料编制","占比45.000000%/35.000000%/20.000000%；保证金勾稽差0.00；所有闭合差异=0","允许增加更多校验表，但不得改变分母、互斥分类、Decimal+ROUND_HALF_UP或百分比精度","百分比只保留2位、计数重叠、公式无缓存或勾稽差非零——统计与交付质量失败"],
 ["常规月度批次治理洞察与执行建议（加分项）","提出至少1条基于实算结果的执行建议，如优先会签A-07、对7份补正申请按缺口类型分组复审、对210000.00元待缴保证金拆分为付款通知清单，或复盘4份不予通过阻断原因","加分项考察把审批底稿转化为招商运营排期、付款催收和准入治理动作的能力","交付物批次审批总览、审批提交队列、统计勾稽","建议必须引用具体申请、数量、金额或比例，不得为空泛表述","允许其他等价洞察，如按L2/L3工作量分配招商经理与总监SLA","只复述结论、无数据支撑，或建议绕过阻断缺陷直接提交——不构成加分"],
]

spec={
 "tid":TID,"s2":"平台招商工作流","s3":"提交商家入驻审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年平台招商、商家入驻审核与准入风控经验，主导过常规月度混合类目入驻审批批次；熟悉主体/品牌/类目资质审核、标准档位保证金核定、阻断与可补正缺陷分级、L1/L2/L3审批路由、提交范围界定、开户付款衔接和批次材料编制；能够把申请、资质、预缴和审批矩阵转化为可审计、可复算、可执行的入驻审批报告。",
 "prompt":prompt,
 "attach_list":"附件01_月度入驻审批任务书与规则.xlsx；附件02_商家入驻申请清单.xlsx；附件03_入驻资质审核材料台账.xlsx；附件04_类目保证金标准与预缴台账.xlsx；附件05_审批分级提交范围与材料矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为入驻审批不是单表状态检查。附件01固化六项资质、缺陷严重度、审批结论、分级和提交范围优先级；附件02提供20份申请的类目组合、店铺类型、主体类型和申请日期；附件03提供执照、授权、专项资质、实名账户、信用风险和一致性证据；附件04提供标准档位、预缴金额和保证金勾稽口径；附件05提供L1/L2/L3矩阵、提交范围边界和批次材料映射。缺任一附件，资质判定、保证金最高档、审批级别、提交范围或材料件数均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"月度商家入驻审批批次报告.xlsx（deliverables/，8个工作表：批次审批总览/资质逐项审核/保证金核定/结论分级提交/批次材料编制/统计勾稽/审批提交队列/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出基准日、阈值、结论、保证金和材料总览；资质表保留20份×6项审核与缺陷级别；保证金表呈现标准档位、预缴、待缴和桥接；结论分级表判定审批结论、级别、范围、岗位、SLA；材料表按范围映射逐户与批次级材料；统计表闭合所有计数、百分比和金额；队列表支持提交执行；说明表保存规则与源数据快照。压缩会丢失证据链与复算路径。",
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

棉朵BloomBaby 2026年11月常规月度入驻审批批次。复核基准日为2026-11-30，对象是20份混合类目商家入驻申请。任务链路为入驻资质审核→标准档位保证金核定→审批结论判定→审批分级→提交范围界定→批次材料编制→提交队列与勾稽闭合。

## 与同波其他题区隔

- 本题是**常规月度混合类目批次**，保证金只执行标准档位。
- T5是**产业带商家集中入驻批次**，核心是单一产业带、差异化保证金和集中审核SLA；本题不写产业带系数、集中产地证据或差异化减免。
- 本题不做大促前材料路由，也不使用组二B的材料完整度/权限矩阵视角。
- 场景终点是入驻审批提交与开户付款衔接，不包含签约材料核验或商家创建后的账户配置。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二A契约；域名是「平台招商与商家增长」，不是「平台生态」。`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 申请：20份；资质：6项/份；判定项：120项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项；阻断{BLOCK_TOTAL}项、可补正{CORR_TOTAL}项。
- 审批结论：同意入驻{CNT["同意入驻"]}、补正后复审{CNT["补正后复审"]}、不予通过{CNT["不予通过"]}，合计{sum(CNT.values())}。
- 审批级别：L1 {LEVEL_CNT["L1标准审批"]}、L2 {LEVEL_CNT["L2经理复核"]}、L3 {LEVEL_CNT["L3总监审批"]}。
- 提交范围：本批提交{SCOPE_CNT["本批提交"]}、会签后提交{SCOPE_CNT["会签后提交"]}、暂缓提交{SCOPE_CNT["暂缓提交"]}、不纳入提交{SCOPE_CNT["不纳入提交"]}。
- 保证金：应缴{DEP["required"]:.2f}元、预缴{DEP["prepaid"]:.2f}元、待缴{DEP["outstanding"]:.2f}元；勾稽差{CLOSURE_DIFFS["deposit_bridge"]:.2f}元。
- 材料：商家级{MERCHANT_MATERIAL_TOTAL}件+批次级{BATCH_LEVEL_MATERIALS}件=总{MATERIAL_GRAND_TOTAL}件。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_月度入驻审批任务书与规则.xlsx、附件02_商家入驻申请清单.xlsx、附件03_入驻资质审核材料台账.xlsx、附件04_类目保证金标准与预缴台账.xlsx、附件05_审批分级提交范围与材料矩阵.xlsx
- `deliverables/`（1）：月度商家入驻审批批次报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
| 场景 | 常规月度入驻审批批次：混合类目、标准保证金档位、资质审核、审批分级、提交范围与批次材料编制 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：入驻资质审核、保证金核定、审批结论判定、审批分级、提交范围界定、批次材料编制。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 复核基准日：2026-11-30；批次关闭目标：2026-12-05。
- 对象：20份混合类目入驻申请、20×6=120项资质判定。
- 资质要件：主体资质、品牌权利、类目专项资质、账户实名、信用风险、材料一致性。
- 保证金：只执行类目标准档位；混合类目取最高档；不使用产业带差异化系数。
- 结论优先级：阻断缺陷→不予通过；可补正缺陷→补正后复审；无缺陷→同意入驻。
- 审批分级：L3=阻断/保证金≥50000/类目数≥3；L2=非L3且补正或类目数=2；其余L1。
- 提交范围：本批提交、会签后提交、暂缓提交、不纳入提交互斥闭合。

## 与同波题目的实质区隔

本题是T3常规月度混合类目入驻审批批次。T5是产业带商家集中入驻批次，重点是单一产业带、差异化保证金、集中审核SLA；本题只使用标准档位，不引入产业带系数或产地集中审核规则。T4使用组二B材料完整度、审批层级路由和权限矩阵视角；本题使用组二A资质审核、保证金核定、审批结论、审批分级、提交范围和批次材料编制视角，域名也是「平台招商与商家增长」。

## 关键数字（stats.json实算）

- 结论：同意{CNT["同意入驻"]}、补正{CNT["补正后复审"]}、不予{CNT["不予通过"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["application_count"]}。
- 判例：同意={ids_text["同意入驻"]}；补正={ids_text["补正后复审"]}；不予={ids_text["不予通过"]}。
- 级别：L1={level_ids["L1标准审批"]}；L2={level_ids["L2经理复核"]}；L3={level_ids["L3总监审批"]}。
- 范围：本批={scope_ids["本批提交"]}；会签={scope_ids["会签后提交"]}；暂缓={scope_ids["暂缓提交"]}；不纳入={scope_ids["不纳入提交"]}。
- 要件：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_CRIT}；阻断{BLOCK_TOTAL}、可补正{CORR_TOTAL}；通过数分布为6项{PASS_COUNT_DIST[6]}份、5项{PASS_COUNT_DIST[5]}份、4项{PASS_COUNT_DIST[4]}份。
- 保证金：应缴{DEP["required"]:.2f}元、预缴{DEP["prepaid"]:.2f}元、待缴{DEP["outstanding"]:.2f}元；档位20000元{DEP_TIER_CNT[20000]}份、30000元{DEP_TIER_CNT[30000]}份、50000元{DEP_TIER_CNT[50000]}份。
- 缴纳：已足额{PAY_CNT["已足额"]}、部分缴纳{PAY_CNT["部分缴纳"]}、未缴纳{PAY_CNT["未缴纳"]}；保证金桥接差{CLOSURE_DIFFS["deposit_bridge"]:.2f}元。
- 材料：商家级{MERCHANT_MATERIAL_TOTAL}件、批次级{BATCH_LEVEL_MATERIALS}件、总{MATERIAL_GRAND_TOTAL}件；闭合差{CLOSURE_DIFFS["material_grand_total"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_月度入驻审批任务书与规则.xlsx、附件02_商家入驻申请清单.xlsx、附件03_入驻资质审核材料台账.xlsx、附件04_类目保证金标准与预缴台账.xlsx、附件05_审批分级提交范围与材料矩阵.xlsx
- deliverables/：月度商家入驻审批批次报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"review_date":REVIEW_DATE.isoformat(),"batch_close":BATCH_CLOSE.isoformat(),
 "license_min_days":LICENSE_MIN_DAYS,"auth_min_days":AUTH_MIN_DAYS,"qualification_min_days":QUAL_MIN_DAYS,"credit_min":CREDIT_MIN,
 "application_summary":{m["id"]:dict(shop=m["shop"],primary=m["primary"],secondary=[m["sec1"],m["sec2"]],category_count=m["category_count"],store_type=m["store_type"],subject_type=m["subject_type"],criteria_pass_count=m["criteria_pass_count"],failed_criteria=[k for k,ok in m["criteria"].items() if not ok],blocking_count=m["block_count"],correctable_count=m["correctable_count"],deposit_required=float(m["deposit_required"]),deposit_prepaid=float(m["prepaid"]),deposit_outstanding=float(m["deposit_outstanding"]),payment_status=m["payment_status"],conclusion=m["conclusion"],approval_level=m["approval_level"],submission_scope=m["submission_scope"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat(),material_base=m["material_base"]) for m in APPS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","conclusions":stats["conclusion_counts"],"approval_levels":stats["approval_level_counts"],"submission_scope":stats["submission_scope_counts"],"criterion_pass_total":TOTAL_PASS,"deposit_required_total":stats["deposit_required_total"],"deposit_outstanding_total":stats["deposit_outstanding_total"],"material_grand_total":MATERIAL_GRAND_TOTAL},ensure_ascii=False))
