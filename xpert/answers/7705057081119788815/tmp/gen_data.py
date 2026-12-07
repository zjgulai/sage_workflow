#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705057081119788815 棉朵BloomBaby 2026-12年货节达人合作审批申请（12候选达人）。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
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

TID = "7705057081119788815"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FESTIVAL = "2026-12年货节"
APPLY_DATE = date(2026, 11, 28)          # 审批申请基准日：会签与商务条款已冻结
ACT_START, ACT_END = date(2026, 12, 1), date(2026, 12, 31)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x):
    return f"{float(x)*100:.6f}%"
def f2(x):
    return float(money(x))

# ---------- 规则常量：附件01/05的输入规则，不是计算结果 ----------
VIOLATION_REJECT = 3        # 近12月违规次数≥3 → 风险驳回（含本数）
RISK_MID, RISK_HIGH = "中", "高"
CONTRACT_MIN_MONTHS = 3     # 授权期限≥3个月（含本数）
PAY_MIN_NODES = 3           # 付款节点≥3（含本数）
ROI_GATE = Decimal("3.00")  # 单达人ROI=预期GMV÷合作预算，门槛3.00
LEVEL3_BUDGET = 150000      # 单达人合作预算≥15万 → L3
LEVEL2_BUDGET = 80000       # 单达人合作预算≥8万 → L2
EXCLUSIVE_L3 = "品牌独家45天排他"
VALID_ENTITIES = [
    "棉朵（上海）母婴科技有限公司",
    "上海星图文化传媒有限公司（授权MCN）",
    "杭州橙光孵化科技有限公司（授权MCN）",
    "北京蓝鲸互动文化有限公司（授权MCN）",
]
VALID_EXCLUSIVITY = ["无排他", "同类目30天排他", "品牌独家45天排他"]
OPINIONS = ["同意", "有条件同意", "反对", "待补充"]
SIGN_TO_FLOW = {"齐全": "可流转", "含条件": "有条件流转", "缺项": "会签待补", "驳回": "不予流转"}
FLOW_IN_PKG = {"可流转", "有条件流转"}   # 计入审批包预算的流转状态
LEVEL_NAMES = {"L1-达人运营专员": "L1", "L2-品牌营销总监": "L2", "L3-总裁办": "L3"}
PLATFORMS = ["抖音", "小红书", "快手"]

# ---------- 达人候选主数据：26字段 ----------
# (达人ID,昵称,平台,母婴细分,粉丝量万,签约MCN,合作形式,
#  近12月违规次数,严重违规标记,违规摘要,内容风险等级,敏感功效宣称次数,
#  报价元,佣金率,样品成本元,预期GMV元,预算科目,
#  合同主体,排他条款,授权期限月,付款节点数,付款节点明细,
#  法务意见,财务意见,品牌意见,会签补充说明)
CREATOR_ROWS = [
 ("KR-01","棉朵亲测日记","抖音","纸尿裤",820,"上海星图文化传媒有限公司","内容种草+直播带货",
  0,"否","","低",0,60000,0.18,8000,450000,"直播带货佣金合作",
  "棉朵（上海）母婴科技有限公司","同类目30天排他",6,3,"订金30%/验收款40%/结算款30%",
  "同意","同意","同意",""),
 ("KR-02","小小辅食研究所","小红书","辅食",560,"上海星图文化传媒有限公司","图文种草",
  1,"否","2026-03违规导流被平台警告","中",1,45000,0.15,5000,280000,"内容种草固定费",
  "上海星图文化传媒有限公司（授权MCN）","无排他",6,3,"订金30%/验收款40%/结算款30%",
  "有条件同意","同意","同意","法务要求补充达人历史内容审核承诺"),
 ("KR-03","快手母婴仓库","快手","睡眠家居",310,"杭州橙光孵化科技有限公司","短视频带货",
  2,"否","2026-05/08低质内容限流","中",0,38000,0.12,4000,150000,"直播带货佣金合作",
  "杭州橙光孵化科技有限公司（授权MCN）","同类目30天排他",4,2,"订金50%/验收结算50%",
  "同意","同意","同意","付款节点仅2个，需补结算节点"),
 ("KR-04","宝宝成长记","抖音","婴儿车出行",1200,"北京蓝鲸互动文化有限公司","直播带货",
  0,"否","","低",0,120000,0.10,12000,900000,"直播带货佣金合作",
  "棉朵（上海）母婴科技有限公司","品牌独家45天排他",12,3,"订金30%/中期40%/结算30%",
  "同意","有条件同意","同意","财务要求GMV达标率条款复核"),
 ("KR-05","奶粉配比实验室","小红书","配方奶粉",430,"上海星图文化传媒有限公司","图文种草",
  4,"是","2025-11医疗功效宣称/2026-02虚假宣传/2026-05导流违规","高",3,55000,0.20,6000,380000,"内容种草固定费",
  "上海星图文化传媒有限公司（授权MCN）","同类目30天排他",6,3,"订金30%/验收款40%/结算款30%",
  "反对","反对","反对","三职能一致反对，不予进入审批包"),
 ("KR-06","三月麻麻快剪","快手","母婴洗护",190,"达人个人工作室","短视频种草",
  0,"否","","低",0,30000,0.08,3000,60000,"内容种草固定费",
  "达人个人工作室","无排他",3,3,"订金30%/验收款40%/结算款30%",
  "同意","同意","同意","签约主体非品牌方或授权MCN"),
 ("KR-07","睡眠顾问Lily","小红书","睡眠家居",670,"上海星图文化传媒有限公司","图文种草",
  1,"否","2026-06标题党被约谈","中",1,52000,0.14,6000,320000,"内容种草固定费",
  "上海星图文化传媒有限公司（授权MCN）","同类目30天排他",6,3,"订金30%/验收款40%/结算款30%",
  "待补充","同意","同意","法务待补达人背景调查"),
 ("KR-08","纸尿裤老爸","抖音","纸尿裤",240,"北京蓝鲸互动文化有限公司","直播带货",
  0,"否","","低",0,40000,0.16,5000,200000,"直播带货佣金合作",
  "棉朵（上海）母婴科技有限公司","同类目30天排他",6,3,"订金30%/验收款40%/结算款30%",
  "同意","同意","有条件同意","品牌要求补充母婴人设说明"),
 ("KR-09","婴童出行志","抖音","婴儿车出行",530,"杭州橙光孵化科技有限公司","直播带货",
  3,"否","2026-01虚假宣传/2026-04导流/2026-08低质内容","高",0,90000,0.11,10000,700000,"直播带货佣金合作",
  "杭州橙光孵化科技有限公司（授权MCN）","品牌独家45天排他",12,3,"订金30%/中期40%/结算30%",
  "同意","同意","同意",""),
 ("KR-10","母婴好物研究所","小红书","综合母婴",890,"北京蓝鲸互动文化有限公司","图文种草",
  0,"否","","低",0,70000,0.13,8000,500000,"内容种草固定费",
  "北京蓝鲸互动文化有限公司（授权MCN）","无排他",4,3,"订金30%/验收款40%/结算款30%",
  "同意","反对","同意","财务认为佣金率超出同类目均值"),
 ("KR-11","快手宝妈联盟","快手","综合母婴",150,"棉朵（上海）母婴科技有限公司","短视频种草",
  1,"否","2026-07评论区引战被警告","中",0,25000,0.09,2000,55000,"内容种草固定费",
  "棉朵（上海）母婴科技有限公司","同类目30天排他",3,3,"订金30%/验收款40%/结算款30%",
  "同意","待补充","同意","财务待补样品成本明细"),
 ("KR-12","辅食自制日记","抖音","辅食",380,"上海星图文化传媒有限公司","直播带货+图文",
  0,"否","","低",0,48000,0.17,6000,260000,"直播带货佣金合作",
  "上海星图文化传媒有限公司（授权MCN）","同类目30天排他",6,4,"订金30%/中期30%/验收20%/质保20%",
  "同意","同意","同意","付款节点4个含质保金"),
]
FIELDS = ["达人ID","昵称","平台","母婴细分","粉丝量万","签约MCN","合作形式",
          "近12月违规次数","严重违规标记","违规摘要","内容风险等级","敏感功效宣称次数",
          "报价元","佣金率","样品成本元","预期GMV元","预算科目",
          "合同主体","排他条款","授权期限月","付款节点数","付款节点明细",
          "法务意见","财务意见","品牌意见","会签补充说明"]

# 历史停播天数（近12月，参考列示不作判定）
HIST_OFFLINE = {"KR-01":0,"KR-02":3,"KR-03":12,"KR-04":0,"KR-05":21,"KR-06":0,
                "KR-07":5,"KR-08":0,"KR-09":9,"KR-10":2,"KR-11":4,"KR-12":0}

# ---------- 逐达人判定实算 ----------
def risk_result(c):
    if c["severe"] == "是" or c["viol"] >= VIOLATION_REJECT or c["risk"] == RISK_HIGH:
        return "驳回"
    if c["viol"] >= 1 or c["risk"] == RISK_MID:
        return "条件通过"
    return "通过"

def contract_items(c):
    return {
        "合同主体": c["entity"] in VALID_ENTITIES,
        "排他条款": c["exclusivity"] in VALID_EXCLUSIVITY,
        "授权期限": c["auth"] >= CONTRACT_MIN_MONTHS,
        "付款节点": c["pay_nodes"] >= PAY_MIN_NODES,
    }

def contract_missing(c):
    return [k for k, v in contract_items(c).items() if not v]

def sign_result(c):
    ops = [c["legal"], c["finance"], c["brand"]]
    if "反对" in ops: return "驳回"
    if "待补充" in ops: return "缺项"
    if "有条件同意" in ops: return "含条件"
    return "齐全"

def admission(c):
    if c["risk_result"] == "驳回": return ("不入选", "风险驳回")
    if c["contract_ok"] < 4: return ("不入选", "合同要件缺项")
    if c["roi"] < ROI_GATE: return ("不入选", "ROI不达标")
    return ("入选", "—")

def flow_status(c):
    if c["admission"] == "不入选": return "—"
    return SIGN_TO_FLOW[c["sign"]]

def approval_level(c):
    if c["flow"] not in FLOW_IN_PKG: return "—"
    if c["budget"] >= LEVEL3_BUDGET or c["exclusivity"] == EXCLUSIVE_L3:
        return "L3-总裁办"
    if (c["budget"] >= LEVEL2_BUDGET or c["risk_result"] == "条件通过"
            or c["flow"] == "有条件流转"):
        return "L2-品牌营销总监"
    return "L1-达人运营专员"

CREATORS = []
for idx, row in enumerate(CREATOR_ROWS):
    c = dict(zip(FIELDS, row))
    c["idx"] = idx
    c["hist_offline"] = HIST_OFFLINE[c["达人ID"]]
    c["viol"] = int(c["近12月违规次数"]); c["severe"] = c["严重违规标记"]
    c["risk"] = c["内容风险等级"]; c["ad_claims"] = int(c["敏感功效宣称次数"])
    c["quote"] = D(c["报价元"]); c["comm"] = D(str(c["佣金率"]))
    c["sample"] = D(c["样品成本元"]); c["gmv"] = D(c["预期GMV元"])
    c["entity"] = c["合同主体"]; c["exclusivity"] = c["排他条款"]
    c["auth"] = int(c["授权期限月"]); c["pay_nodes"] = int(c["付款节点数"])
    c["legal"], c["finance"], c["brand"] = c["法务意见"], c["财务意见"], c["品牌意见"]
    c["budget"] = money(c["quote"] + c["sample"])
    c["est_commission"] = money(c["gmv"] * c["comm"])
    c["roi"] = c["gmv"] / c["budget"]
    c["risk_result"] = risk_result(c)
    citems = contract_items(c)
    c["contract_items"] = citems
    c["contract_ok"] = sum(1 for v in citems.values() if v)
    c["contract_missing"] = contract_missing(c)
    c["sign"] = sign_result(c)
    c["admission"], c["reject_reason"] = admission(c)
    c["flow"] = flow_status(c)
    c["level"] = approval_level(c)
    c["in_pkg"] = 1 if c["flow"] in FLOW_IN_PKG else 0
    CREATORS.append(c)

# ---------- 汇总与断言 ----------
CNT_RISK = Counter(c["risk_result"] for c in CREATORS)
CNT_CONTRACT = Counter(c["contract_ok"] for c in CREATORS)
CNT_SIGN = Counter(c["sign"] for c in CREATORS)
CNT_ADMIT = Counter(c["admission"] for c in CREATORS)
CNT_REASON = Counter(c["reject_reason"] for c in CREATORS if c["admission"] == "不入选")
CNT_FLOW = Counter(c["flow"] for c in CREATORS)
CNT_LEVEL = Counter(c["level"] for c in CREATORS)
PKG_CREATORS = [c for c in CREATORS if c["in_pkg"] == 1]
SELECTED = [c for c in CREATORS if c["admission"] == "入选"]
PKG_BUDGET = sum((c["budget"] for c in PKG_CREATORS), D("0.00"))
PKG_GMV = sum((c["gmv"] for c in PKG_CREATORS), D("0.00"))
PKG_COMM = sum((c["est_commission"] for c in PKG_CREATORS), D("0.00"))
PKG_ROI = PKG_GMV / PKG_BUDGET
SEL_BUDGET = sum((c["budget"] for c in SELECTED), D("0.00"))
SEL_GMV = sum((c["gmv"] for c in SELECTED), D("0.00"))
# 包级会签判定：入选达人×三职能，缺项=待补充、驳回=反对、含条件=有条件同意
SIGN_DEFECT_PENDING = sum(1 for c in SELECTED for op in (c["legal"], c["finance"], c["brand"]) if op == "待补充")
SIGN_DEFECT_REJECT = sum(1 for c in SELECTED for op in (c["legal"], c["finance"], c["brand"]) if op == "反对")
SIGN_CONDITIONAL = sum(1 for c in SELECTED for op in (c["legal"], c["finance"], c["brand"]) if op == "有条件同意")
SIGN_COMPLETE = sum(1 for c in SELECTED for op in (c["legal"], c["finance"], c["brand"]) if op == "同意")
PKG_SIGN_VERDICT = "齐全" if (SIGN_DEFECT_PENDING + SIGN_DEFECT_REJECT) == 0 else "不齐全"

assert len(CREATORS) == 12
assert sum(CNT_ADMIT.values()) == 12
assert sum(v for k, v in CNT_FLOW.items() if k != "—") == CNT_ADMIT["入选"]
assert sum(CNT_LEVEL.values()) == 12
assert PKG_BUDGET == sum((c["budget"] for c in PKG_CREATORS if c["in_pkg"]), D("0.00"))
assert PKG_GMV == sum((c["gmv"] for c in PKG_CREATORS if c["in_pkg"]), D("0.00"))
assert money(PKG_BUDGET) == PKG_BUDGET and money(PKG_GMV) == PKG_GMV
# 边界安全断言：非含本数判定量距阈值足够远；含本数判例显式核对
for c in CREATORS:
    if c["admission"] != "不入选" or c["reject_reason"] != "ROI不达标":
        assert abs(float(c["roi"]) - float(ROI_GATE)) > 0.1 or c["reject_reason"] == "ROI不达标", (c["id"], c["roi"])
    for b in (LEVEL2_BUDGET, LEVEL3_BUDGET):
        assert abs(float(c["budget"]) - b) > 1000, (c["id"], float(c["budget"]), b)
assert sum(1 for c in CREATORS if c["viol"] == VIOLATION_REJECT) >= 1   # KR-09 恰3次含本数驳回
assert sum(1 for c in CREATORS if c["auth"] == CONTRACT_MIN_MONTHS) >= 1  # KR-11 恰3月含本数通过
assert sum(1 for c in CREATORS if c["pay_nodes"] == PAY_MIN_NODES) >= 1   # KR-01等恰3节点含本数通过
print("creators=12 selected=", CNT_ADMIT["入选"], "pkg=", len(PKG_CREATORS),
      "flow=", dict(CNT_FLOW), "levels=", dict(CNT_LEVEL))
print("pkg_budget=", PKG_BUDGET, "pkg_gmv=", PKG_GMV, "pkg_roi=", float(PKG_ROI),
      "pkg_comm=", PKG_COMM, "sign=", dict(CNT_SIGN), "risk=", dict(CNT_RISK))
print("sign defects pending/reject/conditional/complete =",
      SIGN_DEFECT_PENDING, SIGN_DEFECT_REJECT, SIGN_CONDITIONAL, SIGN_COMPLETE)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as e:
            raise AssertionError(f"formula eval failed at {sheet}!{coord}: {formula} -> {e}")
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：审批规则与口径（只含规则与阈值，不含结果数字）
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批任务书",f"{ENTITY} · {FESTIVAL}达人合作审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（品牌：{ENTITY}）达人合作管理条线"],["审批对象","12个候选母婴达人（抖音/小红书/快手）年货节合作申请"],
 ["审批性质","合作前准入审批：风险准入→合同要件→会签→预算核定→层级路由→审批申请包输出"],["审批基准日",APPLY_DATE.isoformat()],
 ["合作期间",f"{ACT_START.isoformat()}至{ACT_END.isoformat()}（{FESTIVAL}）"],["输出","达人合作审批申请包.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"风险准入规则",f"{ENTITY} · 风险准入判定规则（优先级从高到低，首个命中生效）",["判定项","阈值/条件","结果"],[
 ["严重违规一票否决","严重违规标记=是（医疗功效宣称/虚假宣传/违规导流等）","风险准入=驳回"],
 ["违规次数红线","近12月违规次数≥3次（含本数）","风险准入=驳回"],
 ["内容风险等级红线","内容风险等级=高","风险准入=驳回"],
 ["风险观察带","近12月违规次数≥1次 或 内容风险等级=中","风险准入=条件通过"],
 ["默认准入","不满足上述任何条件","风险准入=通过"],
 ["判定顺序","驳回三条件任一命中即驳回；否则观察带命中为条件通过；否则通过","互斥判定"]],
 [18,64,40])
sheet_table(wb,"合同要件与会签规则",f"{ENTITY} · 合同要件清单与会签判定规则",["类别","要件/意见","判定规则"],[
 ["合同要件C1","合同主体须为品牌方或附件02白名单内授权MCN主体","有效→该项通过；个人工作室/未列名主体→缺项"],
 ["合同要件C2","排他条款须为标准三选一：无排他/同类目30天排他/品牌独家45天排他","非标准表述→缺项"],
 ["合同要件C3","授权期限≥3个月（含本数），覆盖合作期+复盘期","不足→缺项"],
 ["合同要件C4","付款节点≥3个（订金/验收/结算或含质保金节点）","不足→缺项"],
 ["要件汇总","4项齐全=合同要件齐全；任一缺项=合同要件缺项","缺项明细逐项列示"],
 ["会签职能","法务/财务/品牌三方会签意见","意见枚举：同意/有条件同意/反对/待补充"],
 ["会签判定","任一职能=反对→会签驳回；任一职能=待补充→会签缺项；任一职能=有条件同意→会签含条件；全部同意→会签齐全","优先级：驳回>缺项>含条件>齐全"],
 ["流转映射","会签齐全→可流转；会签含条件→有条件流转；会签缺项→会签待补；会签驳回→不予流转","仅适用于准入结论=入选的达人"]],
 [18,64,64])
sheet_table(wb,"审批路由与预算口径",f"{ENTITY} · 审批层级路由与预算核定口径",["项目","阈值/公式","判定规则"],[
 ["单达人合作预算","报价+样品成本（元）","佣金不计入固定合作预算，仅列示预估"],
 ["预估佣金","预期GMV×佣金率（元）","参考列示，不进合作预算与ROI分子分母"],
 ["单达人ROI","预期GMV÷单达人合作预算","ROI门槛=3.00；低于门槛→准入结论=不入选（ROI不达标）"],
 ["L3层级","单达人预算≥150,000元 或 排他条款=品牌独家45天排他","总裁办/CMO级审批"],
 ["L2层级","单达人预算≥80,000元 或 风险准入=条件通过 或 流转状态=有条件流转","品牌营销总监审批"],
 ["L1层级","不满足L2/L3条件的包内达人","达人运营经理审批"],
 ["包级预算","Σ可流转+有条件流转达人合作预算","会签待补/不予流转/不入选不计入"],
 ["包级预期GMV","Σ可流转+有条件流转达人预期GMV","同口径"],
 ["包级ROI","包级预期GMV÷包级合作预算","与单达人ROI同门槛3.00参考"],
 ["包级会签判定","入选达人×法务/财务/品牌三职能：待补充=缺项、反对=驳回、有条件同意=含条件、同意=齐全","缺项或驳回任一存在→包级会签不齐全；齐全→可提交审批"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比/比率保留6位小数"],
 ["勾稽要求","计数闭合：12=入选+不入选；包内人数=可流转+有条件流转；预算/GMV/佣金分项合计=合计","所有勾稽差必须为0"]],
 [18,64,64])
wb.save(os.path.join(ATT,"附件01_达人合作审批规则与口径.xlsx"))

# 附件02：达人候选基础信息
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"达人主数据",f"{ENTITY} · {FESTIVAL}候选达人基础信息（12人）",
 ["达人ID","昵称","平台","母婴细分","粉丝量(万)","签约MCN","合作形式"],
 [[c["达人ID"],c["昵称"],c["平台"],c["母婴细分"],c["粉丝量万"],c["签约MCN"],c["合作形式"]] for c in CREATORS],
 [12,18,10,14,12,34,16],{5:INT},
 ["12个候选达人覆盖抖音/小红书/快手三平台；粉丝量为2026-11平台后台口径。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 达人基础信息口径",["字段","说明"],[
 ["达人ID","KR-01至KR-12，审批包内唯一标识"],
 ["平台","抖音/小红书/快手，按达人主要活跃平台归类"],
 ["母婴细分","纸尿裤/辅食/婴儿车出行/睡眠家居/母婴洗护/配方奶粉/综合母婴"],
 ["粉丝量","万为单位的平台粉丝数，供体量参考不作准入条件"],
 ["签约MCN","达人当前签约机构；合同主体须为品牌方或授权MCN"],
 ["合作形式","内容种草/直播带货/短视频带货及组合形式"],
 ["数据时点","基础信息截至2026-11-28审批基准日"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_达人候选基础信息.xlsx"))

# 附件03：达人风险与历史记录
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"风险台账",f"{ENTITY} · 候选达人风险与历史违规记录",
 ["达人ID","昵称","近12月违规次数","严重违规标记","违规摘要","内容风险等级","敏感功效宣称次数","历史停播天数"],
 [[c["达人ID"],c["昵称"],c["近12月违规次数"],c["严重违规标记"],c["违规摘要"] or "无",c["内容风险等级"],c["敏感功效宣称次数"],c["hist_offline"]] for c in CREATORS],
 [12,18,16,14,56,14,16,14],{3:INT,7:INT,8:INT},
 ["近12月=2025-12至2026-11；严重违规标记=是表示存在医疗功效宣称/虚假宣传/违规导流等一票否决情形。"])
sheet_table(wb,"风险口径",f"{ENTITY} · 风险记录口径",["字段","口径","说明"],[
 ["近12月违规次数","平台违规记录+品牌侧投诉核查合计","含警告、限流、约谈、下架等处分"],
 ["严重违规标记","存在医疗功效宣称/虚假宣传/违规导流任一记录","标记=是触发风险准入驳回"],
 ["内容风险等级","低/中/高三级","综合历史内容、宣称与舆情评定；高触发驳回、中进观察带"],
 ["敏感功效宣称次数","近12月笔记/视频中医疗功效类宣称次数","参考列示，不直接判定"],
 ["历史停播天数","近12月累计停播天数","参考列示，不直接判定"],
 ["判定优先级","严重违规→违规次数≥3→风险等级=高→观察带→通过","详见附件01风险准入规则"]],
 [18,44,72])
wb.save(os.path.join(ATT,"附件03_达人风险与历史记录.xlsx"))

# 附件04：合作商务报价与合同要件
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商务报价",f"{ENTITY} · 候选达人合作商务报价",
 ["达人ID","昵称","报价(元)","佣金率","样品成本(元)","预期GMV(元)","预算科目"],
 [[c["达人ID"],c["昵称"],f2(c["quote"]),float(c["comm"]),f2(c["sample"]),f2(c["gmv"]),c["预算科目"]] for c in CREATORS],
 [12,18,14,10,14,16,18],{3:NUM2,4:'0.00%',5:NUM2,6:NUM2},
 ["报价为达人基础合作费（不含佣金）；样品成本为寄样实物成本；预期GMV为达人承诺口径，均需审批复核。"])
sheet_table(wb,"合同要件",f"{ENTITY} · 合同要件与商务条款台账",
 ["达人ID","昵称","合同主体","排他条款","授权期限(月)","付款节点数","付款节点明细"],
 [[c["达人ID"],c["昵称"],c["合同主体"],c["排他条款"],c["授权期限月"],c["付款节点数"],c["付款节点明细"]] for c in CREATORS],
 [12,18,44,16,14,12,44],{5:INT,6:INT},
 ["合同主体白名单见附件01；授权期限须≥3个月；付款节点须≥3个。"])
sheet_table(wb,"商务口径",f"{ENTITY} · 商务报价与合同口径",["字段","口径","说明"],[
 ["报价","达人基础合作费（元）","不含佣金与样品成本"],
 ["佣金率","按成交GMV计提的分佣比例","预估佣金=预期GMV×佣金率，仅参考列示"],
 ["样品成本","寄样实物成本（元）","计入单达人合作预算"],
 ["预期GMV","达人承诺的合作期预估成交（元）","ROI分子；口径为达人承诺需复核"],
 ["单达人合作预算","报价+样品成本","审批层级路由与包级预算的分母口径"],
 ["合同主体","签约相对方","须为品牌方或附件01白名单授权MCN"],
 ["排他条款","同类目/品牌独家排他安排","标准三选一，非标准表述视为缺项"],
 ["授权期限","内容授权与肖像授权月数","≥3个月含本数"],
 ["付款节点","订金/验收/结算等付款安排数","≥3个含本数"]],
 [18,44,72])
wb.save(os.path.join(ATT,"附件04_合作商务报价与合同要件.xlsx"))

# 附件05：法务财务品牌会签意见
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"会签台账",f"{ENTITY} · 法务/财务/品牌三方会签意见",
 ["达人ID","昵称","法务意见","财务意见","品牌意见","会签补充说明"],
 [[c["达人ID"],c["昵称"],c["法务意见"],c["财务意见"],c["品牌意见"],c["会签补充说明"] or "—"] for c in CREATORS],
 [12,18,14,14,14,52],None,
 ["意见枚举：同意/有条件同意/反对/待补充；判定优先级：驳回>缺项>含条件>齐全。"])
sheet_table(wb,"会签口径",f"{ENTITY} · 会签判定口径",["项目","口径","说明"],[
 ["会签职能","法务/财务/品牌三方","三职能意见齐全才可提交审批"],
 ["会签驳回","任一职能=反对","该达人不予流转"],
 ["会签缺项","任一职能=待补充","该达人会签待补，暂缓流转"],
 ["会签含条件","任一职能=有条件同意且无反对/待补充","有条件流转，条件落实后生效"],
 ["会签齐全","三职能全部=同意","可流转"],
 ["包级会签判定","入选达人范围内三职能意见缺陷统计","待补充=缺项、反对=驳回；任一存在→包级会签不齐全"],
 ["流转状态","可流转/有条件流转计入审批包预算","会签待补/不予流转暂缓，不入选不进入本环节"]],
 [18,44,72])
wb.save(os.path.join(ATT,"附件05_法务财务品牌会签意见.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)

# 审批底稿快照：公式唯一数据源（27列×12行，行4-15）
SNAP_HDR=["达人ID","昵称","平台","母婴细分","粉丝量万","签约MCN","合作形式",
          "近12月违规次数","严重违规标记","违规摘要","内容风险等级","敏感功效宣称次数",
          "报价(元)","佣金率","样品成本(元)","预期GMV(元)","预算科目",
          "合同主体","排他条款","授权期限(月)","付款节点数","付款节点明细",
          "法务意见","财务意见","品牌意见","会签补充说明","历史停播天数"]
ws=wb.create_sheet("审批底稿快照")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}达人合作审批底稿快照（12候选达人×27字段）").font=TF
ws.merge_cells("A1:AA1")
for j,h in enumerate(SNAP_HDR,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
snap_fmts={5:INT,8:INT,12:INT,13:NUM2,14:'0.00%',15:NUM2,16:NUM2,20:INT,21:INT,27:INT}
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[c[f] if c[f] not in ("",None) else "—" for f in FIELDS]+[c["hist_offline"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=snap_fmts.get(j))
ws.cell(17,1,"口径：本表为交付物全部公式的唯一数据源，取自附件02~05输入；金额单位元，"
              "比率小数，日期口径见附件01。判定结果不落本表，由逐项判定表公式产出。").font=NF
ws.merge_cells("A17:AA17")
autowidth(ws,[12,16,10,14,10,30,16,12,12,34,12,12,12,10,12,14,16,40,16,12,10,36,10,10,10,30,10]); wrap_all(ws,1); ws.freeze_panes="A4"
SNAP="'审批底稿快照'!$A$4:$AA$15"
JUDGE="'达人逐项判定'!$A$4:$AF$15"
BUD="'预算核定复算'!$A$4:$L$15"

# 达人逐项判定：36列，行4-15
JUDGE_HDR=["达人ID","昵称","平台","母婴细分","粉丝量万",
 "近12月违规次数","严重违规标记","内容风险等级","报价(元)","佣金率","样品成本(元)","预期GMV(元)","预算科目",
 "合同主体","排他条款","授权期限(月)","付款节点数","法务意见","财务意见","品牌意见",
 "风险准入结果","合同要件齐全数","合同要件缺项数","会签结果","单达人合作预算","预估佣金(参考)","单达人ROI","ROI判定",
 "准入结论","不入选主因","流转状态","审批层级"]
ws=wb.create_sheet("达人逐项判定")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}12候选达人逐项判定（风险准入→合同要件→会签→ROI→流转→层级）").font=TF
ws.merge_cells("A1:AF1")
for j,h in enumerate(JUDGE_HDR,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
ENT_OR='OR('+','.join(f'N{{r}}="{e}"' for e in VALID_ENTITIES)+')'
EXC_OR='OR(O{r}="无排他",O{r}="同类目30天排他",O{r}="'+EXCLUSIVE_L3+'")'
judge_fmts={5:INT,9:NUM2,10:'0.00%',11:NUM2,12:NUM2,16:INT,17:INT,27:'0.000000',22:INT,23:INT}
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[None]*32
    vals[0]=c["达人ID"]; vals[1]=c["昵称"]; vals[2]=c["平台"]; vals[3]=c["母婴细分"]; vals[4]=c["粉丝量万"]
    vals[12]=c["预算科目"]
    # VLOOKUP列：输出列->(底稿列号,期望值)
    vl_map=[(6,8,c["近12月违规次数"]),(7,9,c["严重违规标记"]),(8,11,c["内容风险等级"]),
            (9,13,float(c["quote"])),(10,14,float(c["comm"])),(11,15,float(c["sample"])),
            (12,16,float(c["gmv"])),
            (14,18,c["合同主体"]),(15,19,c["排他条款"]),(16,20,c["授权期限月"]),(17,21,c["付款节点数"]),
            (18,23,c["法务意见"]),(19,24,c["财务意见"]),(20,25,c["品牌意见"])]
    for col,scol,exp in vl_map:
        vals[col-1]=(f'=VLOOKUP($A{r},{SNAP},{scol},FALSE)',exp)
    # 计算列 U-AF (21-32)
    vals[20]=(f'=IF(OR(G{r}="是",F{r}>=\'审批申请包总览\'!$B$11,H{r}="{RISK_HIGH}"),"驳回",'
              f'IF(OR(F{r}>=1,H{r}="{RISK_MID}"),"条件通过","通过"))',c["risk_result"])
    vals[21]=(f'=IF({ENT_OR.format(r=r)},1,0)+IF({EXC_OR.format(r=r)},1,0)+IF(P{r}>=\'审批申请包总览\'!$B$9,1,0)+IF(Q{r}>=\'审批申请包总览\'!$B$10,1,0)',c["contract_ok"])
    vals[22]=(f'=4-V{r}',4-c["contract_ok"])
    vals[23]=(f'=IF(OR(R{r}="反对",S{r}="反对",T{r}="反对"),"驳回",'
              f'IF(OR(R{r}="待补充",S{r}="待补充",T{r}="待补充"),"缺项",'
              f'IF(OR(R{r}="有条件同意",S{r}="有条件同意",T{r}="有条件同意"),"含条件","齐全")))',c["sign"])
    vals[24]=(f'=I{r}+K{r}',float(c["budget"]))
    vals[25]=(f'=ROUND(L{r}*J{r},2)',float(c["est_commission"]))
    vals[26]=(f'=L{r}/MAX(Y{r},1)',float(c["roi"]))
    vals[27]=(f'=IF(AA{r}>=\'审批申请包总览\'!$B$6,"达标","不达标")',"达标" if c["roi"]>=ROI_GATE else "不达标")
    vals[28]=(f'=IF(U{r}="驳回","不入选",IF(W{r}>0,"不入选",IF(AB{r}="不达标","不入选","入选")))',c["admission"])
    vals[29]=(f'=IF(AC{r}="入选","—",IF(U{r}="驳回","风险驳回",IF(W{r}>0,"合同要件缺项","ROI不达标")))',c["reject_reason"])
    vals[30]=(f'=IF(AC{r}="不入选","—",IF(X{r}="驳回","不予流转",IF(X{r}="缺项","会签待补",'
              f'IF(X{r}="含条件","有条件流转","可流转"))))',c["flow"])
    vals[31]=(f'=IF(OR(AE{r}="可流转",AE{r}="有条件流转"),'
              f'IF(OR(Y{r}>=\'审批申请包总览\'!$B$7,O{r}="{EXCLUSIVE_L3}"),"L3-总裁办",'
              f'IF(OR(Y{r}>=\'审批申请包总览\'!$B$8,U{r}="条件通过",AE{r}="有条件流转"),"L2-品牌营销总监","L1-达人运营专员")),"—")',c["level"])
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=judge_fmts.get(j))
ws.cell(17,1,"判定口径：风险准入驳回三条件（严重违规/违规≥3次/风险等级高）→合同要件4项→会签三职能→"
              "ROI≥3.00→准入结论；入选后按会签映射流转状态，包内（可流转+有条件流转）按预算/风险/会签条件路由L1/L2/L3。"
              "阈值参数见'审批申请包总览'B列。").font=NF
ws.merge_cells("A17:AF17"); ws.row_dimensions[17].height=42
autowidth(ws,[11,15,9,13,10,11,11,12,11,9,12,13,14,38,15,11,10,9,9,9,11,10,10,9,13,12,11,11,10,10,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable sheets: 底稿+逐项判定 done, formulas so far:",len(CACHE))

def route_reason(c):
    if c["level"] == "—": return "不入选或暂缓流转，不参与审批层级路由"
    if c["level"] == "L3-总裁办":
        rs=[]
        if c["budget"] >= LEVEL3_BUDGET: rs.append("单达人预算≥15万")
        if c["exclusivity"] == EXCLUSIVE_L3: rs.append("品牌独家45天排他")
        return "L3："+"、".join(rs)
    if c["level"] == "L2-品牌营销总监":
        rs=[]
        if c["budget"] >= LEVEL2_BUDGET: rs.append("单达人预算≥8万")
        if c["risk_result"] == "条件通过": rs.append("风险准入条件通过")
        if c["flow"] == "有条件流转": rs.append("会签含条件")
        return "L2："+"、".join(rs)
    return "L1：包内且预算<8万、风险通过、会签齐全"

# 审批层级路由：12行全量，行4-15
ws=wb.create_sheet("审批层级路由")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}审批层级路由（仅可流转+有条件流转计入L1/L2/L3）").font=TF
ws.merge_cells("A1:J1")
route_hdr=["达人ID","昵称","平台","母婴细分","单达人预算(元)","风险准入","会签结果","流转状态","审批层级","路由依据"]
for j,h in enumerate(route_hdr,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[c["达人ID"],
      (f'=VLOOKUP($A{r},{JUDGE},2,FALSE)',c["昵称"]),
      (f'=VLOOKUP($A{r},{JUDGE},3,FALSE)',c["平台"]),
      (f'=VLOOKUP($A{r},{JUDGE},4,FALSE)',c["母婴细分"]),
      (f'=VLOOKUP($A{r},{JUDGE},25,FALSE)',float(c["budget"])),
      (f'=VLOOKUP($A{r},{JUDGE},21,FALSE)',c["risk_result"]),
      (f'=VLOOKUP($A{r},{JUDGE},24,FALSE)',c["sign"]),
      (f'=VLOOKUP($A{r},{JUDGE},31,FALSE)',c["flow"]),
      (f'=VLOOKUP($A{r},{JUDGE},32,FALSE)',c["level"]),
      route_reason(c)]
    fmts={5:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,17,1,"层级分布",bold=True); ws.merge_cells("A17:E17")
route_sum=[
 ("包内达人数(可流转+有条件流转)",f'=COUNTIF(H4:H15,"可流转")+COUNTIF(H4:H15,"有条件流转")',len(PKG_CREATORS)),
 ("L1-达人运营专员",'=COUNTIF(I4:I15,"L1-达人运营专员")',CNT_LEVEL["L1-达人运营专员"]),
 ("L2-品牌营销总监",'=COUNTIF(I4:I15,"L2-品牌营销总监")',CNT_LEVEL["L2-品牌营销总监"]),
 ("L3-总裁办",'=COUNTIF(I4:I15,"L3-总裁办")',CNT_LEVEL["L3-总裁办"]),
 ("未路由(不入选/暂缓)",'=COUNTIF(I4:I15,"—")',CNT_LEVEL["—"]),
 ("达人覆盖合计","=SUM(B19:B22)",12),
]
for k,(name,fml,exp) in enumerate(route_sum,18):
    put(ws,k,1,name); put(ws,k,2,(fml,exp),fmt=INT)
    put(ws,k,3,"L3=预算≥15万或品牌独家45天排他；L2=预算≥8万或风险条件通过或会签含条件；L1=其余包内达人" if k==18 else "")
autowidth(ws,[11,15,9,13,14,11,9,12,16,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 预算核定复算：13列，行4-15
ws=wb.create_sheet("预算核定复算")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}单达人预算与包级核定复算").font=TF
ws.merge_cells("A1:M1")
bud_hdr=["达人ID","报价(元)","样品成本(元)","单达人合作预算(元)","预期GMV(元)","佣金率","预估佣金(元)","单达人ROI","ROI判定",
         "准入结论","流转状态","计入审批包","入选口径"]
for j,h in enumerate(bud_hdr,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[c["达人ID"],
      (f'=VLOOKUP($A{r},{SNAP},13,FALSE)',float(c["quote"])),
      (f'=VLOOKUP($A{r},{SNAP},15,FALSE)',float(c["sample"])),
      (f'=B{r}+C{r}',float(c["budget"])),
      (f'=VLOOKUP($A{r},{SNAP},16,FALSE)',float(c["gmv"])),
      (f'=VLOOKUP($A{r},{SNAP},14,FALSE)',float(c["comm"])),
      (f'=ROUND(E{r}*F{r},2)',float(c["est_commission"])),
      (f'=E{r}/MAX(D{r},1)',float(c["roi"])),
      (f'=IF(H{r}>=\'审批申请包总览\'!$B$6,"达标","不达标")',"达标" if c["roi"]>=ROI_GATE else "不达标"),
      (f'=VLOOKUP($A{r},{JUDGE},29,FALSE)',c["admission"]),
      (f'=VLOOKUP($A{r},{JUDGE},31,FALSE)',c["flow"]),
      (f'=IF(OR(K{r}="可流转",K{r}="有条件流转"),1,0)',c["in_pkg"]),
      (f'=IF(J{r}="入选",1,0)',1 if c["admission"]=="入选" else 0)]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:'0.000000',6:'0.00%',7:NUM2,8:'0.000000',12:INT,13:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,16,1,"合计(12人全口径)",bold=True)
for col,exp in [(4,sum(float(c["budget"]) for c in CREATORS)),(5,sum(float(c["gmv"]) for c in CREATORS)),
                (7,sum(float(c["est_commission"]) for c in CREATORS)),(12,len(PKG_CREATORS)),(13,CNT_ADMIT["入选"])]:
    L={4:"D",5:"E",7:"G",12:"L",13:"M"}[col]
    put(ws,16,{4:4,5:5,7:7,12:12,13:13}[col],(f'=SUM({L}4:{L}15)',exp),fmt=NUM2 if col in (4,5,7) else INT,bold=True)
put(ws,18,1,"审批包口径（可流转+有条件流转）",bold=True)
pkg_rows=[
 ("计入审批包人数",18,'=SUM(L4:L15)',len(PKG_CREATORS),INT),
 ("包级合作预算(元)",19,'=SUMIFS(D4:D15,L4:L15,1)',float(PKG_BUDGET),NUM2),
 ("包级预期GMV(元)",20,'=SUMIFS(E4:E15,L4:L15,1)',float(PKG_GMV),NUM2),
 ("包级预估佣金(元)",21,'=SUMIFS(G4:G15,L4:L15,1)',float(PKG_COMM),NUM2),
 ("包级ROI",22,'=IF(D19=0,0,D20/D19)',float(PKG_ROI),'0.000000'),
 ("包级ROI判定",23,'=IF(D22>=\'审批申请包总览\'!$B$6,"达标","不达标")',"达标" if PKG_ROI>=ROI_GATE else "不达标",None),
]
for name,rn,fml,exp,fmt in pkg_rows:
    put(ws,rn,1,name,bold=True); put(ws,rn,4,(fml,exp),fmt=fmt)
put(ws,25,1,"入选口径（含会签暂缓/驳回，不计入审批包预算）",bold=True)
sel_rows=[
 ("入选人数",26,'=SUM(M4:M15)',CNT_ADMIT["入选"],INT),
 ("入选预算合计(元)",27,'=SUMIFS(D4:D15,M4:M15,1)',float(SEL_BUDGET),NUM2),
 ("入选预期GMV合计(元)",28,'=SUMIFS(E4:E15,M4:M15,1)',float(SEL_GMV),NUM2),
]
for name,rn,fml,exp,fmt in sel_rows:
    put(ws,rn,1,name,bold=True); put(ws,rn,4,(fml,exp),fmt=fmt)
autowidth(ws,[11,12,12,15,13,9,13,11,10,10,10,10,9,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 合同要件与会签核对：17列，行4-15
ws=wb.create_sheet("合同要件与会签核对")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}合同要件与三方会签逐项核对").font=TF
ws.merge_cells("A1:Q1")
chk_hdr=["达人ID","昵称","合同主体","排他条款","授权期限(月)","付款节点数",
         "C1合同主体","C2排他条款","C3授权期限","C4付款节点","要件齐全数","要件缺项数",
         "法务意见","财务意见","品牌意见","会签结果","复核结论"]
for j,h in enumerate(chk_hdr,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
chk_fmts={5:INT,6:INT,11:INT,12:INT}
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[c["达人ID"],
      (f'=VLOOKUP($A{r},{SNAP},2,FALSE)',c["昵称"]),
      (f'=VLOOKUP($A{r},{SNAP},18,FALSE)',c["合同主体"]),
      (f'=VLOOKUP($A{r},{SNAP},19,FALSE)',c["排他条款"]),
      (f'=VLOOKUP($A{r},{SNAP},20,FALSE)',c["授权期限月"]),
      (f'=VLOOKUP($A{r},{SNAP},21,FALSE)',c["付款节点数"]),
      (f'=IF(OR('+','.join(f'C{r}="{e}"' for e in VALID_ENTITIES)+'),"通过","缺项")',"通过" if c["contract_items"]["合同主体"] else "缺项"),
      (f'=IF(OR(D{r}="无排他",D{r}="同类目30天排他",D{r}="{EXCLUSIVE_L3}"),"通过","缺项")',"通过" if c["contract_items"]["排他条款"] else "缺项"),
      (f'=IF(E{r}>=\'审批申请包总览\'!$B$9,"通过","缺项")',"通过" if c["contract_items"]["授权期限"] else "缺项"),
      (f'=IF(F{r}>=\'审批申请包总览\'!$B$10,"通过","缺项")',"通过" if c["contract_items"]["付款节点"] else "缺项"),
      (f'=IF(G{r}="通过",1,0)+IF(H{r}="通过",1,0)+IF(I{r}="通过",1,0)+IF(J{r}="通过",1,0)',c["contract_ok"]),
      (f'=4-K{r}',4-c["contract_ok"]),
      (f'=VLOOKUP($A{r},{SNAP},23,FALSE)',c["法务意见"]),
      (f'=VLOOKUP($A{r},{SNAP},24,FALSE)',c["财务意见"]),
      (f'=VLOOKUP($A{r},{SNAP},25,FALSE)',c["品牌意见"]),
      (f'=IF(OR(M{r}="反对",N{r}="反对",O{r}="反对"),"驳回",'
       f'IF(OR(M{r}="待补充",N{r}="待补充",O{r}="待补充"),"缺项",'
       f'IF(OR(M{r}="有条件同意",N{r}="有条件同意",O{r}="有条件同意"),"含条件","齐全")))',c["sign"]),
      (f'=IF(AND(K{r}=\'达人逐项判定\'!V{r},P{r}=\'达人逐项判定\'!X{r}),"一致","不一致")',"一致")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=chk_fmts.get(j))
ws.cell(17,1,"要件白名单见附件01；会签意见枚举：同意/有条件同意/反对/待补充；"
              "复核结论列将本表要件数与会签结果回查'达人逐项判定'V/X列，须全部一致。").font=NF
ws.merge_cells("A17:Q17"); ws.row_dimensions[17].height=30
autowidth(ws,[11,15,40,15,11,10,10,10,10,10,10,10,9,9,9,9,10]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable sheets: +路由/预算/要件 done, formulas:",len(CACHE))

# 审批申请包总览
ws=wb.create_sheet("审批申请包总览")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}达人合作审批申请包总览").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"审批基准日",APPLY_DATE,"yyyy-mm-dd"),(4,"年货节合作期间",f"{ACT_START.isoformat()}至{ACT_END.isoformat()}",None),
 (5,"候选达人总数",("=COUNTA('达人逐项判定'!A4:A15)",12),INT),
 (6,"ROI门槛",float(ROI_GATE),'0.00'),(7,"L3预算界(元)",LEVEL3_BUDGET,NUM2),(8,"L2预算界(元)",LEVEL2_BUDGET,NUM2),
 (9,"授权期限下限(月)",CONTRACT_MIN_MONTHS,INT),(10,"付款节点下限(个)",PAY_MIN_NODES,INT),
 (11,"违规次数驳回界(次)",VIOLATION_REJECT,INT),(12,"L3独家条款",EXCLUSIVE_L3,None),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,14,1,"审批结论汇总",bold=True); ws.merge_cells("A14:C14")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,15,j,h,bold=True,fill=HDR)
J="'达人逐项判定'"
summary=[
 ("风险准入-通过",f'=COUNTIF({J}!U4:U15,"通过")',6,None),
 ("风险准入-条件通过",f'=COUNTIF({J}!U4:U15,"条件通过")',4,None),
 ("风险准入-驳回",f'=COUNTIF({J}!U4:U15,"驳回")',2,None),
 ("风险准入合计","=SUM(B16:B18)",12,INT),
 ("合同要件-齐全(4/4)",f'=COUNTIF({J}!V4:V15,4)',10,INT),
 ("合同要件-缺项达人","=B5-B20",2,INT),
 ("会签-齐全",f'=COUNTIF({J}!X4:X15,"齐全")',5,None),
 ("会签-含条件",f'=COUNTIF({J}!X4:X15,"含条件")',3,None),
 ("会签-缺项",f'=COUNTIF({J}!X4:X15,"缺项")',2,None),
 ("会签-驳回",f'=COUNTIF({J}!X4:X15,"驳回")',2,None),
 ("会签合计","=SUM(B22:B25)",12,INT),
 ("准入-入选",f'=COUNTIF({J}!AC4:AC15,"入选")',7,None),
 ("准入-不入选",f'=COUNTIF({J}!AC4:AC15,"不入选")',5,None),
 ("准入合计","=SUM(B27:B28)",12,INT),
 ("不入选-风险驳回",f'=COUNTIF({J}!AD4:AD15,"风险驳回")',2,None),
 ("不入选-合同要件缺项",f'=COUNTIF({J}!AD4:AD15,"合同要件缺项")',2,None),
 ("不入选-ROI不达标",f'=COUNTIF({J}!AD4:AD15,"ROI不达标")',1,None),
 ("流转-可流转",f'=COUNTIF({J}!AE4:AE15,"可流转")',2,None),
 ("流转-有条件流转",f'=COUNTIF({J}!AE4:AE15,"有条件流转")',3,None),
 ("流转-会签待补",f'=COUNTIF({J}!AE4:AE15,"会签待补")',1,None),
 ("流转-不予流转",f'=COUNTIF({J}!AE4:AE15,"不予流转")',1,None),
 ("流转-不入选",f'=COUNTIF({J}!AE4:AE15,"—")',5,None),
 ("流转合计","=SUM(B33:B37)",12,INT),
 ("审批层级-L1",f'=COUNTIF({J}!AF4:AF15,"L1-达人运营专员")',2,None),
 ("审批层级-L2",f'=COUNTIF({J}!AF4:AF15,"L2-品牌营销总监")',2,None),
 ("审批层级-L3",f'=COUNTIF({J}!AF4:AF15,"L3-总裁办")',1,None),
 ("审批层级-未路由",f'=COUNTIF({J}!AF4:AF15,"—")',7,None),
 ("层级合计","=SUM(B39:B42)",12,INT),
 ("包级合作预算(元)","='预算核定复算'!D19",float(PKG_BUDGET),NUM2),
 ("包级预期GMV(元)","='预算核定复算'!D20",float(PKG_GMV),NUM2),
 ("包级预估佣金(元)","='预算核定复算'!D21",float(PKG_COMM),NUM2),
 ("包级ROI","='预算核定复算'!D22",float(PKG_ROI),'0.000000'),
 ("包级会签判定","=IF('统计与核验'!B19+'统计与核验'!B20=0,\"齐全\",\"不齐全\")","不齐全",None),
]
for i,(name,fml,exp,fmt) in enumerate(summary,16):
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=fmt)
    put(ws,i,3,"达人逐项判定逐行判定结果汇总" if "COUNTIF" in fml or "COUNTA" in fml or "SUM(" in fml else "预算核定复算包级口径" if "预算核定" in fml else "统计与核验会签缺陷统计")
pkg_note=(f"审批包结论：{len(PKG_CREATORS)}人可提交审批"
          f"（L1×{CNT_LEVEL['L1-达人运营专员']}、L2×{CNT_LEVEL['L2-品牌营销总监']}、L3×{CNT_LEVEL['L3-总裁办']}），"
          f"包级预算{PKG_BUDGET:,.2f}元、预期GMV{PKG_GMV:,.2f}元、ROI{float(PKG_ROI):.6f}；"
          f"KR-07会签待补、KR-10会签驳回暂缓，待会签补齐后另行提交。")
put(ws,50,1,"审批包结论",bold=True); put(ws,50,2,pkg_note); ws.merge_cells("B50:D50")
autowidth(ws,[30,60,30,10]); wrap_all(ws,1); ws.freeze_panes="A16"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · {FESTIVAL}统计闭合与勾稽核验").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
J="'达人逐项判定'"
stats_rows=[
 ("达人总数",("=COUNTA('达人逐项判定'!A4:A15)",12),"12个候选达人全覆盖"),
 ("准入-入选",(f'=COUNTIF({J}!AC4:AC15,"入选")',7),"风险+要件+ROI三关通过"),
 ("准入-不入选",(f'=COUNTIF({J}!AC4:AC15,"不入选")',5),"含暂缓会签达人外的全部排除"),
 ("不入选主因-风险驳回",(f'=COUNTIF({J}!AD4:AD15,"风险驳回")',2),"KR-05/KR-09"),
 ("不入选主因-合同要件缺项",(f'=COUNTIF({J}!AD4:AD15,"合同要件缺项")',2),"KR-03/KR-06"),
 ("不入选主因-ROI不达标",(f'=COUNTIF({J}!AD4:AD15,"ROI不达标")',1),"KR-11"),
 ("流转-可流转",(f'=COUNTIF({J}!AE4:AE15,"可流转")',2),"会签齐全"),
 ("流转-有条件流转",(f'=COUNTIF({J}!AE4:AE15,"有条件流转")',3),"会签含条件"),
 ("流转-会签待补",(f'=COUNTIF({J}!AE4:AE15,"会签待补")',1),"KR-07"),
 ("流转-不予流转",(f'=COUNTIF({J}!AE4:AE15,"不予流转")',1),"KR-10"),
 ("流转-不入选",(f'=COUNTIF({J}!AE4:AE15,"—")',5),"不进入会签环节"),
 ("审批层级-L1",(f'=COUNTIF({J}!AF4:AF15,"L1-达人运营专员")',2),"包内低预算低风险"),
 ("审批层级-L2",(f'=COUNTIF({J}!AF4:AF15,"L2-品牌营销总监")',2),"预算/条件触发"),
 ("审批层级-L3",(f'=COUNTIF({J}!AF4:AF15,"L3-总裁办")',1),"独家条款触发"),
 ("审批层级-未路由",(f'=COUNTIF({J}!AF4:AF15,"—")',7),"不入选+暂缓"),
 ("包级会签-缺项处数",(f'=COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$R$4:$R$15,"待补充")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$S$4:$S$15,"待补充")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$T$4:$T$15,"待补充")',1),"入选×三职能待补充计数"),
 ("包级会签-驳回处数",(f'=COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$R$4:$R$15,"反对")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$S$4:$S$15,"反对")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$T$4:$T$15,"反对")',1),"入选×三职能反对计数"),
 ("包级会签-含条件处数",(f'=COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$R$4:$R$15,"有条件同意")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$S$4:$S$15,"有条件同意")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$T$4:$T$15,"有条件同意")',3),"入选×三职能有条件同意计数"),
 ("包级会签-齐全处数",(f'=COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$R$4:$R$15,"同意")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$S$4:$S$15,"同意")'
   f'+COUNTIFS({J}!$AC$4:$AC$15,"入选",{J}!$T$4:$T$15,"同意")',16),"入选×三职能同意计数"),
 ("包级会签判定",("=IF(B19+B20=0,\"齐全\",\"不齐全\")","不齐全"),"缺项或驳回任一存在→不齐全"),
 ("计入审批包人数",("='预算核定复算'!D18",5),"可流转+有条件流转"),
 ("包级合作预算(元)",("='预算核定复算'!D19",float(PKG_BUDGET)),"SUMIFS计入审批包"),
 ("包级预期GMV(元)",("='预算核定复算'!D20",float(PKG_GMV)),"同口径"),
 ("包级ROI",("='预算核定复算'!D22",float(PKG_ROI)),"GMV÷预算"),
 ("入选预算合计-含暂缓(元)",("='预算核定复算'!D27",float(SEL_BUDGET)),"入选口径对照"),
 ("入选预期GMV合计-含暂缓(元)",("='预算核定复算'!D28",float(SEL_GMV)),"入选口径对照"),
 ("计数闭合差",("=B4-B5-B6",0),"12=入选7+不入选5"),
 ("金额勾稽差(元)",("=ROUND('预算核定复算'!D19-SUMIFS('达人逐项判定'!$Y$4:$Y$15,'达人逐项判定'!$AE$4:$AE$15,\"可流转\")-SUMIFS('达人逐项判定'!$Y$4:$Y$15,'达人逐项判定'!$AE$4:$AE$15,\"有条件流转\"),2)",0.0),"预算核定SUMIFS=逐项判定双口径SUMIFS"),
 ("ROI不达标达人数",(f'=COUNTIF({J}!AB4:AB15,"不达标")',2),"KR-06/KR-11单达人ROI<3.00"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：计数闭合12=入选+不入选；流转合计=12；层级合计=12；金额勾稽差=0.00。",
 "包级会签判定范围=入选达人（含会签待补/驳回）；待补与驳回达人不计入审批包预算。",
 "单达人ROI=预期GMV÷(报价+样品成本)；预估佣金=预期GMV×佣金率，仅参考列示。",
 "审批层级仅对可流转+有条件流转达人路由；不入选与暂缓达人层级列为—。"]
for k,n in enumerate(notes,36):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[30,16,14,56]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable sheets: +总览/核验 done, formulas:",len(CACHE))

# ---------- formula semantics validation + save ----------
formula_semantics_max_error = validate_formula_semantics(wb)
print("formula_semantics_max_error=",formula_semantics_max_error)
out=os.path.join(DEL,"达人合作审批申请包.xlsx")
save_cached(wb,out)
formula_count=len(EXPECT); cached=len(EXPECT)
print("saved",out,"sheets=",wb.sheetnames,"formulas=",formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
PLATFORM_COUNTS = Counter(c["平台"] for c in CREATORS)
RISK_IDS = {k: "、".join(c["达人ID"] for c in CREATORS if c["risk_result"] == k) for k in ["通过", "条件通过", "驳回"]}
CONTRACT_MISSING_IDS = {k: "、".join(c["达人ID"] for c in CREATORS if k in c["contract_missing"]) for k in ["合同主体", "排他条款", "授权期限", "付款节点"]}
ADMIT_REASON_IDS = {k: "、".join(c["达人ID"] for c in CREATORS if c["reject_reason"] == k) for k in ["风险驳回", "合同要件缺项", "ROI不达标"]}
FLOW_IDS = {k: "、".join(c["达人ID"] for c in CREATORS if c["flow"] == k) for k in ["可流转", "有条件流转", "会签待补", "不予流转", "—"]}
LEVEL_IDS = {k: "、".join(c["达人ID"] for c in CREATORS if c["level"] == k) for k in ["L1-达人运营专员", "L2-品牌营销总监", "L3-总裁办", "—"]}
PKG_LEVEL_IDS = {k: "、".join(c["达人ID"] for c in PKG_CREATORS if c["level"] == k) for k in ["L1-达人运营专员", "L2-品牌营销总监", "L3-总裁办"]}
ROI_FAIL_IDS = "、".join(c["达人ID"] for c in CREATORS if c["roi"] < ROI_GATE)
CREATOR_SUMMARY = {c["达人ID"]: dict(
    nickname=c["昵称"], platform=c["平台"], subcategory=c["母婴细分"], fans_wan=c["粉丝量万"],
    viol_12m=c["viol"], severe=c["severe"], risk_level=c["risk"], ad_claims=c["ad_claims"],
    quote=float(c["quote"]), comm_rate=float(c["comm"]), sample=float(c["sample"]), gmv=float(c["gmv"]),
    budget=float(c["budget"]), est_commission=float(c["est_commission"]), roi=float(c["roi"]),
    entity=c["合同主体"], exclusivity=c["排他条款"], auth_months=c["auth"], pay_nodes=c["pay_nodes"],
    legal=c["legal"], finance=c["finance"], brand=c["brand"],
    risk_result=c["risk_result"], contract_ok=c["contract_ok"], contract_missing=c["contract_missing"],
    sign=c["sign"], admission=c["admission"], reject_reason=c["reject_reason"],
    flow=c["flow"], level=c["level"], in_pkg=c["in_pkg"]) for c in CREATORS}
BOUNDARY_CASES = {
    "violation_exact_reject": [c["达人ID"] for c in CREATORS if c["viol"] == VIOLATION_REJECT],
    "auth_exact_min": [c["达人ID"] for c in CREATORS if c["auth"] == CONTRACT_MIN_MONTHS],
    "pay_nodes_exact_min": [c["达人ID"] for c in CREATORS if c["pay_nodes"] == PAY_MIN_NODES],
    "pay_nodes_below_min": [c["达人ID"] for c in CREATORS if c["pay_nodes"] < PAY_MIN_NODES],
    "entity_invalid": [c["达人ID"] for c in CREATORS if "合同主体" in c["contract_missing"]],
    "roi_below_gate": [c["达人ID"] for c in CREATORS if c["roi"] < ROI_GATE],
    "l3_by_exclusivity_only": [c["达人ID"] for c in PKG_CREATORS if c["budget"] < LEVEL3_BUDGET and c["exclusivity"] == EXCLUSIVE_L3],
}
stats_core = {
    "creator_total": len(CREATORS),
    "platform_counts": dict(PLATFORM_COUNTS),
    "risk_result_counts": {k: CNT_RISK.get(k, 0) for k in ["通过", "条件通过", "驳回"]},
    "risk_result_ids": RISK_IDS,
    "contract_ok_counts": {str(k): v for k, v in sorted(CNT_CONTRACT.items())},
    "contract_missing_item_ids": CONTRACT_MISSING_IDS,
    "contract_deficit_creator_ids": "、".join(c["达人ID"] for c in CREATORS if c["contract_ok"] < 4).split("、"),
    "sign_counts": {k: CNT_SIGN.get(k, 0) for k in ["齐全", "含条件", "缺项", "驳回"]},
    "admission_counts": {k: CNT_ADMIT.get(k, 0) for k in ["入选", "不入选"]},
    "reject_reason_counts": {k: CNT_REASON.get(k, 0) for k in ["风险驳回", "合同要件缺项", "ROI不达标"]},
    "reject_reason_ids": ADMIT_REASON_IDS,
    "flow_counts": {k: CNT_FLOW.get(k, 0) for k in ["可流转", "有条件流转", "会签待补", "不予流转", "—"]},
    "flow_ids": FLOW_IDS,
    "level_counts": {k: CNT_LEVEL.get(k, 0) for k in ["L1-达人运营专员", "L2-品牌营销总监", "L3-总裁办", "—"]},
    "level_ids": LEVEL_IDS,
    "pkg_level_ids": PKG_LEVEL_IDS,
    "pkg_creator_count": len(PKG_CREATORS),
    "pkg_creator_ids": "、".join(c["达人ID"] for c in PKG_CREATORS),
    "pkg_budget": float(PKG_BUDGET), "pkg_gmv": float(PKG_GMV),
    "pkg_roi": float(PKG_ROI), "pkg_commission": float(PKG_COMM),
    "selected_count": len(SELECTED),
    "selected_budget": float(SEL_BUDGET), "selected_gmv": float(SEL_GMV),
    "pkg_sign_verdict": PKG_SIGN_VERDICT,
    "sign_defect_counts": {"待补充": SIGN_DEFECT_PENDING, "反对": SIGN_DEFECT_REJECT,
                           "有条件同意": SIGN_CONDITIONAL, "同意": SIGN_COMPLETE},
    "roi_below_gate_count": sum(1 for c in CREATORS if c["roi"] < ROI_GATE),
    "roi_below_gate_ids": ROI_FAIL_IDS.split("、") if ROI_FAIL_IDS else [],
    "boundary_cases": BOUNDARY_CASES,
    "creator_summary": CREATOR_SUMMARY,
}

skill_desc = "达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建库、筛选评估、内容风险核查、合作谈判、回报测算、履约管理与效果复盘的全生命周期管理。"
roles = "达人运营专员、KOL合作经理、社媒营销专员、品牌营销中心、达人商务、营销分析"
ability_options = "风险准入判定 ||| 审批层级路由 ||| 合同要件核对 ||| 包级会签判定 ||| 预算核定计算 ||| 审批申请包输出"

risk_summary = "、".join(f"{k}{CNT_RISK.get(k,0)}人" for k in ["通过", "条件通过", "驳回"])
contract_summary = "、".join(f"要件{k}{v}人" for k, v in sorted(CNT_CONTRACT.items(), reverse=True))
sign_summary = "、".join(f"{k}{CNT_SIGN.get(k,0)}人" for k in ["齐全", "含条件", "缺项", "驳回"])
admit_summary = "、".join(f"{k}{CNT_ADMIT.get(k,0)}人" for k in ["入选", "不入选"])
reason_summary = "、".join(f"{k}{CNT_REASON.get(k,0)}人（{'、'.join(ADMIT_REASON_IDS[k].split('、'))}）" for k in ["风险驳回", "合同要件缺项", "ROI不达标"] if CNT_REASON.get(k))
flow_summary = "、".join(f"{k}{CNT_FLOW.get(k,0)}人" for k in ["可流转", "有条件流转", "会签待补", "不予流转", "—"])
level_summary = "、".join(f"{LEVEL_NAMES.get(k,k)}×{CNT_LEVEL.get(k,0)}" for k in ["L1-达人运营专员", "L2-品牌营销总监", "L3-总裁办", "—"])
pkg_level_summary = "、".join(f"{LEVEL_NAMES[k]}×{len([c for c in PKG_CREATORS if c['level']==k])}（{'、'.join(PKG_LEVEL_IDS[k].split('、'))}）" for k in ["L1-达人运营专员", "L2-品牌营销总监", "L3-总裁办"])
platform_summary = "、".join(f"{k}{v}人" for k, v in PLATFORM_COUNTS.items())

prompt = f"""你是{ENTITY}品牌营销中心的达人运营专员。{FESTIVAL}（{ACT_START.isoformat()}至{ACT_END.isoformat()}）达人合作审批申请已进入会签冻结阶段（审批基准日{APPLY_DATE.isoformat()}），需对{len(CREATORS)}个候选母婴达人（{platform_summary}）完成合作审批申请包编制，供品牌、法务、财务三级会签使用。

现提供：附件01达人合作审批规则与口径（风险准入、合同要件、会签、预算与层级全部阈值及含本数边界）；附件02达人候选基础信息（{len(CREATORS)}人基础档案、报价、佣金率、样品成本、预期GMV、预算科目）；附件03达人风险与历史记录（近12月违规次数、严重违规标记、违规摘要、内容风险等级、敏感功效宣称次数、历史停播天数）；附件04合作商务报价与合同要件（合同主体、排他条款、授权期限、付款节点与明细）；附件05法务财务品牌会签意见（三职能逐人意见与补充说明）。

请输出《达人合作审批申请包.xlsx》，须包含：①逐达人风险准入判定——严重违规标记、近12月违规次数≥{VIOLATION_REJECT}次（含本数）、内容风险等级为高，任一命中即驳回，其次违规≥1次或风险中判条件通过，否则通过；②合同要件核对——合同主体须为品牌方或白名单授权MCN、排他条款须为标准三选一、授权期限≥{CONTRACT_MIN_MONTHS}个月（含本数）、付款节点≥{PAY_MIN_NODES}个（含本数），4项齐全方可入选；③三职能会签判定——反对优先于待补充、待补充优先于有条件同意，再映射流转状态（齐全→可流转、含条件→有条件流转、缺项→会签待补、驳回→不予流转）；④准入结论——风险驳回、要件缺项、ROI<3.00依次判定不入选主因；⑤审批层级路由——仅可流转与有条件流转计入包内，按单达人预算≥15万或品牌独家45天排他路由L3、预算≥8万或条件通过/含条件流转路由L2、其余L1；⑥预算核定——单达人合作预算=报价+样品成本，包级预算/GMV/预估佣金/ROI须闭合，金额Decimal保留2位、比率保留6位小数。

注意：全部判定阈值含本数，恰压线样本必须按规则判定而非四舍五入；会签待补与驳回达人不计入审批包预算；附件数据不得直接当作判定结论，所有汇总须能从附件01~05独立复算。"""

golden = f"""《达人合作审批申请包》目标结论
（{ENTITY} · {FESTIVAL} · 审批基准日{APPLY_DATE.isoformat()} · 合作期{ACT_START.isoformat()}至{ACT_END.isoformat()}）

一、总体结论
{len(CREATORS)}个候选达人全部完成逐项判定：风险准入{risk_summary}；合同要件{contract_summary}；三职能会签{sign_summary}。准入结论{admit_summary}，不入选主因为{reason_summary}。流转状态{flow_summary}；审批层级{level_summary}。

二、风险准入判定
驳回{CNT_RISK['驳回']}人：KR-05（严重违规标记=是+近12月违规4次+风险等级高）、KR-09（违规次数恰为{VIOLATION_REJECT}次含本数+风险等级高）；条件通过{CNT_RISK['条件通过']}人（KR-02/KR-03/KR-07/KR-11，违规1~2次或风险中）；通过{CNT_RISK['通过']}人。严重违规、违规≥{VIOLATION_REJECT}次、风险等级高三条驳回线互斥优先。

三、合同要件核对
4项要件（主体/排他/授权/付款节点）齐全{CNT_CONTRACT[4]}人、缺项{CNT_CONTRACT[3]}人。缺项判例：KR-03付款节点仅{[c for c in CREATORS if c['达人ID']=='KR-03'][0]['pay_nodes']}个<3；KR-06合同主体为达人个人工作室、不在白名单。含本数判例：KR-11授权期限恰{CONTRACT_MIN_MONTHS}个月通过、KR-01等付款节点恰{PAY_MIN_NODES}个通过、KR-12付款节点{[c for c in CREATORS if c['达人ID']=='KR-12'][0]['pay_nodes']}个含质保金节点。

四、会签判定与流转
会签结果：齐全{CNT_SIGN['齐全']}人、含条件{CNT_SIGN['含条件']}人（KR-02法务/KR-04财务/KR-08品牌有条件同意）、缺项{CNT_SIGN['缺项']}人（KR-07法务待补充、KR-11财务待补充——KR-11已因ROI不达标出局）、驳回{CNT_SIGN['驳回']}人（KR-05三职能反对、KR-10财务反对）。流转映射后：可流转{CNT_FLOW['可流转']}人（KR-01/KR-12）、有条件流转{CNT_FLOW['有条件流转']}人（KR-02/KR-04/KR-08）、会签待补{CNT_FLOW['会签待补']}人（KR-07）、不予流转{CNT_FLOW['不予流转']}人（KR-10）、不入选{CNT_FLOW['—']}人。

五、准入结论与审批层级
入选{CNT_ADMIT['入选']}人、不入选{CNT_ADMIT['不入选']}人；不入选主因按风险驳回→要件缺项→ROI不达标优先级判定。审批包内{len(PKG_CREATORS)}人（可流转+有条件流转），层级路由{pkg_level_summary}；KR-04单达人预算{float([c for c in CREATORS if c['达人ID']=='KR-04'][0]['budget']):,.2f}元虽低于15万界，但命中品牌独家45天排他条款路由L3。

六、预算核定与包级会签
审批包{len(PKG_CREATORS)}人：合作预算合计{float(PKG_BUDGET):,.2f}元、预期GMV{float(PKG_GMV):,.2f}元、预估佣金{float(PKG_COMM):,.2f}元、包级ROI{float(PKG_ROI):.6f}（≥{float(ROI_GATE):.2f}达标）；单达人ROI=预期GMV÷(报价+样品成本)，ROI<{float(ROI_GATE):.2f}达人数{sum(1 for c in CREATORS if c['roi']<ROI_GATE)}（KR-06/KR-11）。入选口径（含暂缓）对照：预算{float(SEL_BUDGET):,.2f}元、GMV{float(SEL_GMV):,.2f}元。包级会签判定：入选达人×三职能共{len(SELECTED)*3}处意见中待补充{SIGN_DEFECT_PENDING}处、反对{SIGN_DEFECT_REJECT}处、有条件同意{SIGN_CONDITIONAL}处、同意{SIGN_COMPLETE}处——存在待补与驳回，包级会签判定为「{PKG_SIGN_VERDICT}」，KR-07/KR-10暂缓，待会签补齐后另行提交。

七、交付要求
交付物须保留底稿快照、逐项判定、层级路由、预算核定、要件会签核对、总览与统计核验全链路；全部公式含OOXML缓存、可独立复算；金额Decimal+ROUND_HALF_UP保留2位、比率6位小数；附件输入不得泄漏判定结果。"""

steps = [
    "锁定判定口径：读取附件01规则与阈值（违规≥3次含本数、授权≥3月、付款≥3节点、ROI≥3.00、L3≥15万或独家45天排他、L2≥8万或条件项），建立逐达人判定主键。",
    "执行风险准入：逐人核对严重违规标记、近12月违规次数与内容风险等级，按驳回优先、条件通过次之、通过兜底输出风险准入结果。",
    "核对合同要件：逐人核验合同主体白名单、排他条款枚举、授权期限与付款节点四项，输出齐全数与缺项明细。",
    "判定会签与流转：按反对>待补充>有条件同意>齐全优先级汇总三职能意见，映射流转状态并确定入选/不入选主因。",
    "路由审批层级与核定预算：仅对包内达人按预算/风险/会签条件路由L1/L2/L3；复算单达人预算、包级预算/GMV/佣金/ROI并完成包级会签判定。",
    "输出审批申请包：编制含底稿快照、逐项判定、路由、预算、要件核对、总览与统计核验的工作簿，全部公式含OOXML缓存并闭合计数与金额勾稽。",
]

rubrics = [
    ["风险准入判定正确", f"{len(CREATORS)}人全部判定；驳回{CNT_RISK['驳回']}人（KR-05严重违规+4次+高风险、KR-09违规恰{VIOLATION_REJECT}次含本数+高风险）、条件通过{CNT_RISK['条件通过']}人、通过{CNT_RISK['通过']}人", "风险准入是合作前第一道门禁，三条驳回线（严重违规/违规≥3次含本数/风险等级高）须互斥优先，漏判或错分会直接放进高风险达人", "附件01风险准入规则、附件03风险与历史记录、交付物达人逐项判定U列", f"驳回/条件通过/通过={CNT_RISK['驳回']}/{CNT_RISK['条件通过']}/{CNT_RISK['通过']}；KR-09违规次数恰{VIOLATION_REJECT}按含本数驳回；容差±0人", "允许调整判定展示顺序，但驳回三条件、含本数边界与优先级不得变化", "把KR-09按'未达3次'放行、把KR-05漏掉严重标记、条件通过与驳回混淆——准入判定失败"],
    ["合同要件核对正确", f"4项要件（主体/排他/授权/付款节点）齐全{CNT_CONTRACT[4]}人、缺项{CNT_CONTRACT[3]}人（KR-03付款节点{[c for c in CREATORS if c['达人ID']=='KR-03'][0]['pay_nodes']}<3、KR-06主体非白名单）；KR-11授权恰{CONTRACT_MIN_MONTHS}月、KR-01等付款恰{PAY_MIN_NODES}节点均含本数通过", "合同要件决定商务条款可执行性，主体白名单与节点数是硬约束，恰压线样本是本题专门设计的判例", "附件01要件规则、附件04商务报价与合同要件、交付物逐项判定V/W列与要件核对表", f"齐全{CNT_CONTRACT[4]}人、缺项{CNT_CONTRACT[3]}人；授权≥{CONTRACT_MIN_MONTHS}月、付款≥{PAY_MIN_NODES}节点含本数；容差±0人", "允许增加要件说明列，但白名单口径、三选一排他枚举与含本数边界不得变化", "把达人个人工作室当有效主体、把付款2节点判通过、把授权恰3月误判缺项——要件核对错误"],
    ["会签判定与流转映射正确", f"会签齐全{CNT_SIGN['齐全']}人、含条件{CNT_SIGN['含条件']}人、缺项{CNT_SIGN['缺项']}人、驳回{CNT_SIGN['驳回']}人；流转可流转{CNT_FLOW['可流转']}人、有条件流转{CNT_FLOW['有条件流转']}人、会签待补{CNT_FLOW['会签待补']}人、不予流转{CNT_FLOW['不予流转']}人", "三职能意见须按反对>待补充>有条件同意>齐全优先级收敛，流转状态决定是否进入审批包", "附件05会签意见、交付物逐项判定X/AE列与要件核对表会签结果", f"会签四类计数={CNT_SIGN['齐全']}/{CNT_SIGN['含条件']}/{CNT_SIGN['缺项']}/{CNT_SIGN['驳回']}；流转计数={CNT_FLOW['可流转']}/{CNT_FLOW['有条件流转']}/{CNT_FLOW['会签待补']}/{CNT_FLOW['不予流转']}/{CNT_FLOW['—']}；容差±0", "允许调整意见展示格式，但优先级顺序与流转映射不得变化", "把KR-07待补充当齐全放行、把KR-10财务反对漏判、含条件与齐全混淆——会签映射错误"],
    ["准入结论与不入选主因正确", f"入选{CNT_ADMIT['入选']}人、不入选{CNT_ADMIT['不入选']}人；主因=风险驳回{CNT_REASON['风险驳回']}（KR-05/KR-09）、要件缺项{CNT_REASON['合同要件缺项']}（KR-03/KR-06）、ROI不达标{CNT_REASON['ROI不达标']}（KR-11，ROI{float([c for c in CREATORS if c['达人ID']=='KR-11'][0]['roi']):.6f}）", "准入结论是审批包成员资格的最终判定，主因须按风险驳回→要件缺项→ROI优先级归集，多因命中只记首要原因", "交付物逐项判定AC/AD列、审批申请包总览准入汇总、统计与核验", f"入选{CNT_ADMIT['入选']}人、不入选{CNT_ADMIT['不入选']}人；主因计数2/2/1；容差±0", "允许增加主因说明列，但优先级与互斥归集不得变化", "把KR-11按要件缺项误归、把多因达人重复计入多个主因、入选人数不闭合——准入结论错误"],
    ["审批层级路由正确", f"仅包内{len(PKG_CREATORS)}人路由：L1×{CNT_LEVEL['L1-达人运营专员']}（KR-01/KR-12）、L2×{CNT_LEVEL['L2-品牌营销总监']}（KR-02/KR-08）、L3×{CNT_LEVEL['L3-总裁办']}（KR-04命中独家45天排他）；其余{CNT_LEVEL['—']}人未路由", "层级路由决定审批链长度，L3触发条件为预算≥15万或品牌独家45天排他、L2为预算≥8万或条件通过/含条件流转，须先界定包内范围再判级", "附件01层级规则、交付物逐项判定AF列与审批层级路由表", f"L1/L2/L3/未路由={CNT_LEVEL['L1-达人运营专员']}/{CNT_LEVEL['L2-品牌营销总监']}/{CNT_LEVEL['L3-总裁办']}/{CNT_LEVEL['—']}；KR-04预算{float([c for c in CREATORS if c['达人ID']=='KR-04'][0]['budget']):,.2f}元<15万仍因独家排他路由L3；容差±0", "允许调整路由依据文案，但触发条件优先级与包内范围不得变化", "把KR-04按预算不足降级、把KR-07/KR-10暂缓达人误路由、L2条件漏判——层级路由错误"],
    ["预算核定计算正确", f"单达人预算=报价+样品成本；审批包{len(PKG_CREATORS)}人预算{float(PKG_BUDGET):,.2f}元、GMV{float(PKG_GMV):,.2f}元、预估佣金{float(PKG_COMM):,.2f}元、ROI{float(PKG_ROI):.6f}；入选口径对照预算{float(SEL_BUDGET):,.2f}元、GMV{float(SEL_GMV):,.2f}元", "预算核定是审批包的财务边界，包级口径只含可流转+有条件流转，入选口径含暂缓须分列对照", "附件02报价与成本、附件04商务条款、交付物预算核定复算与总览", f"包级预算{float(PKG_BUDGET):,.2f}元、GMV{float(PKG_GMV):,.2f}元、佣金{float(PKG_COMM):,.2f}元、ROI{float(PKG_ROI):.6f}；金额容差±0.01、比率6位小数", "允许增加分达人预算明细列，但包级SUMIFS口径与入选对照口径不得混用", "把样品成本漏加、把会签待补/驳回计入包级预算、佣金率用错基数——预算核定错误"],
    ["包级会签判定正确", f"入选达人×三职能共{len(SELECTED)*3}处意见：待补充{SIGN_DEFECT_PENDING}处（KR-07法务）、反对{SIGN_DEFECT_REJECT}处（KR-10财务）、有条件同意{SIGN_CONDITIONAL}处、同意{SIGN_COMPLETE}处；包级会签判定「{PKG_SIGN_VERDICT}」，KR-07/KR-10暂缓", "包级会签是审批包能否提交的最后闸门，缺项或驳回任一存在即不齐全，暂缓达人不得计入审批包预算", "附件05会签意见、交付物统计与核验包级会签统计、总览判定", f"待补{SIGN_DEFECT_PENDING}/反对{SIGN_DEFECT_REJECT}/含条件{SIGN_CONDITIONAL}/同意{SIGN_COMPLETE}；合计{len(SELECTED)*3}；判定={PKG_SIGN_VERDICT}；容差±0处", "允许增加会签说明列，但统计范围限定入选达人、缺陷优先级不得变化", "把包级会签判齐全放行、把KR-10财务反对漏计、把暂缓达人计入包级预算——会签判定错误"],
    ["数据勾稽与闭合正确", f"计数闭合：{len(CREATORS)}={CNT_ADMIT['入选']}+{CNT_ADMIT['不入选']}；流转合计{sum(CNT_FLOW.values())}、层级合计{sum(CNT_LEVEL.values())}均={len(CREATORS)}；包级预算勾稽差0.00；金额Decimal+ROUND_HALF_UP 2位、比率6位小数", "审批申请包是审计证据，计数与金额不闭合则任何单项判定都无法复核", "附件01口径、交付物统计与核验、预算核定复算勾稽行", f"闭合差全部0；ROI比率6位小数如{float(PKG_ROI):.6f}；金额2位小数；容差±0", "允许调整核验表行序，但闭合等式与精度口径不得变化", "计数不闭合、金额勾稽差非零、浮点随意舍入、比率未达6位——勾稽失败"],
    ["交付物完整性与可追溯正确", f"交付物7表（底稿快照/逐项判定/层级路由/预算核定/要件会签核对/总览/统计核验），真实公式{formula_count}个含OOXML缓存、回读零误差；附件01~05为判定输入且不含结果数字", "审批申请包须可被法务财务品牌三方独立复算，公式缓存与底稿快照是可追溯链路的核心", "附件01~05全部输入、交付物全部工作表与公式缓存", f"公式{formula_count}个、缓存{cached}个、语义复算最大误差{formula_semantics_max_error}；7表齐全；容差0", "允许增加图表或说明页，但不得删除底稿、判定、路由、预算、核对、核验任一链路", "只给静态结论无公式、公式无缓存、附件泄漏判定结果、缺核验表——不可追溯"],
    ["审批治理洞察与执行建议（加分项）", f"基于实算提出至少1条治理建议，如KR-07法务待补{[c for c in CREATORS if c['达人ID']=='KR-07'][0]['会签补充说明'][:20]}…、KR-10财务反对佣金率{float([c for c in CREATORS if c['达人ID']=='KR-10'][0]['comm']):.2f}超均值、KR-04独家45天排他触发L3的预算影响、或KR-09恰3次违规的边界复核机制", "加分项考察把判定结果转化为合作治理动作的能力：会签补件清单、独家条款成本、违规边界复核与预算效率", "交付物总览审批包结论、逐项判定会签与层级列、统计与核验", "建议须引用具体达人ID、会签意见、条款或金额，不得为空泛表述", "允许提出其他等价建议，如先补KR-07背景调查、复核KR-10佣金率、评估独家排他溢价", "只复述统计结果无治理动作，或建议绕过会签/要件规则直接放行——不构成加分"],
]

spec = {
    "tid": TID, "s2": "达人筛选与合作工作流", "s3": "提交达人合作审批", "industry": "品牌营销",
    "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年品牌营销与达人合作运营经验，主导过母婴品牌年货节/大促达人招募与审批；熟悉抖音/小红书/快手达人风险核查、违规历史判定、合同要件审查、法务财务品牌三方会签、预算核定与ROI测算、L1/L2/L3审批层级路由；能够把分散的达人档案、报价、合同条款和会签意见编译为可审计、可复算、可提交的合作审批申请包。",
    "prompt": prompt,
    "attach_list": "附件01_达人合作审批规则与口径.xlsx；附件02_达人候选基础信息.xlsx；附件03_达人风险与历史记录.xlsx；附件04_合作商务报价与合同要件.xlsx；附件05_法务财务品牌会签意见.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为达人合作审批不是单表判定。附件01固化风险准入、合同要件、会签、预算与层级全部阈值及含本数边界；附件02提供12个候选达人基础档案、报价、佣金率、样品成本与预期GMV；附件03提供违规历史、严重标记、内容风险等级与敏感功效宣称；附件04提供合同主体、排他条款、授权期限与付款节点；附件05提供法务财务品牌三职能会签意见。缺任一附件，准入判定、要件核对、会签收敛、预算核定或层级路由均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "达人合作审批申请包.xlsx（deliverables/，7个工作表：审批底稿快照/达人逐项判定/审批层级路由/预算核定复算/合同要件与会签核对/审批申请包总览/统计与核验，真实公式含OOXML缓存）",
    "long_attach2": "交付物含7张工作表：底稿快照固化12达人×27字段输入；逐项判定保留风险准入、要件、会签、ROI、准入、流转、层级全链路公式；层级路由与预算核定分列包内口径；要件会签核对表可回查逐项判定；总览汇总全部计数与包级指标；统计核验表完成计数闭合与金额勾稽。压缩会丢失判例证据、公式链路和审计口径。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "达人运营专员",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|") + " [6/6]"
task_md = f'''---
title: 提交达人合作审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交达人合作审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 品牌营销 |
| 二级Skill | 达人筛选与合作工作流 |
| 三级Skill | 提交达人合作审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026-12年货节达人合作审批申请。任务链路为风险准入判定→合同要件核对→三职能会签判定→流转状态映射→准入结论→审批层级路由→预算核定计算→审批申请包输出，对12个抖音/小红书/快手候选母婴达人编制审批包。

## 边界判例

- 违规次数：KR-09恰{VIOLATION_REJECT}次含本数驳回，KR-05严重违规+4次+高风险驳回。
- 授权期限：KR-11恰{CONTRACT_MIN_MONTHS}个月含本数通过要件（但ROI{float([c for c in CREATORS if c['达人ID']=='KR-11'][0]['roi']):.6f}不达标出局）。
- 付款节点：KR-03仅2个<3缺项；KR-01等恰{PAY_MIN_NODES}个含本数通过；KR-12有4个含质保金。
- 层级：KR-04预算{float([c for c in CREATORS if c['达人ID']=='KR-04'][0]['budget']):,.2f}元<15万界，靠品牌独家45天排他路由L3。
- 会签：KR-07法务待补充→会签待补不计入审批包；KR-10财务反对→不予流转。
- 计数闭合：12={CNT_ADMIT['入选']}+{CNT_ADMIT['不入选']}；流转合计12；层级合计12。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组一契约；`ability_options` 写剥掉旧 `[6/6]` 后缀的6项原文，`ability_pick=[0,1,2,3,4,5]`，构建器自动合成 `[6/6]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 候选：{len(CREATORS)}人（{platform_summary}）。
- 风险准入：{risk_summary}；驳回={RISK_IDS['驳回']}、条件通过={RISK_IDS['条件通过']}。
- 合同要件：齐全{CNT_CONTRACT[4]}人、缺项{CNT_CONTRACT[3]}人（{'、'.join(CONTRACT_MISSING_IDS['合同主体'].split('、')) if CONTRACT_MISSING_IDS['合同主体'] else '无'}主体缺项；{'、'.join(CONTRACT_MISSING_IDS['付款节点'].split('、')) if CONTRACT_MISSING_IDS['付款节点'] else '无'}付款缺项）。
- 会签：{sign_summary}；流转：{flow_summary}。
- 准入：{admit_summary}；主因={reason_summary}。
- 层级（全量）：{level_summary}；包内{len(PKG_CREATORS)}人={pkg_level_summary}。
- 审批包：预算{float(PKG_BUDGET):,.2f}元、GMV{float(PKG_GMV):,.2f}元、佣金{float(PKG_COMM):,.2f}元、ROI{float(PKG_ROI):.6f}；包级会签「{PKG_SIGN_VERDICT}」（待补{SIGN_DEFECT_PENDING}/反对{SIGN_DEFECT_REJECT}/含条件{SIGN_CONDITIONAL}/同意{SIGN_COMPLETE}）。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_达人合作审批规则与口径.xlsx、附件02_达人候选基础信息.xlsx、附件03_达人风险与历史记录.xlsx、附件04_合作商务报价与合同要件.xlsx、附件05_法务财务品牌会签意见.xlsx
- `deliverables/`（1）：达人合作审批申请包.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 提交达人合作审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交达人合作审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 达人筛选与合作工作流 |
| 三级Skill | 提交达人合作审批 |
| 场景 | 2026-12年货节达人合作审批申请：12个候选母婴达人风险准入、合同要件、会签、层级路由、预算核定与审批包输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：风险准入判定、审批层级路由、合同要件核对、包级会签判定、预算核定计算、审批申请包输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 数据：{len(CREATORS)}个候选达人（{platform_summary}），审批基准日{APPLY_DATE.isoformat()}，合作期{ACT_START.isoformat()}至{ACT_END.isoformat()}。
- 风险准入驳回三线：严重违规标记=是、近12月违规次数≥{VIOLATION_REJECT}（含本数）、内容风险等级=高。
- 合同要件4项：主体白名单、排他三选一、授权≥{CONTRACT_MIN_MONTHS}月（含本数）、付款节点≥{PAY_MIN_NODES}个（含本数）。
- 会签优先级：反对>待补充>有条件同意>齐全；流转映射齐全→可流转、含条件→有条件流转、缺项→会签待补、驳回→不予流转。
- 层级：仅包内（可流转+有条件流转）路由；L3=预算≥15万或品牌独家45天排他，L2=预算≥8万或条件通过/含条件流转，其余L1。
- 预算：单达人=报价+样品成本；包级只含包内达人；ROI=预期GMV÷预算，门槛{float(ROI_GATE):.2f}。

## 与同波题目的实质区隔

本题是组一"提交达人合作审批"，核心在合作前准入审批链（风险→要件→会签→层级→预算→申请包）；不是达人历史表现核验（T2/T3 组二，核验战绩/内容数据真实性与分层），也不是受众匹配度分析（T4 P2，画像重合度）。KR-09恰3次违规、KR-11恰3月授权、KR-04独家排他触发L3、KR-07待补/KR-10反对暂缓是本题特有判例。

## 关键数字（stats.json实算）

- 风险准入：{risk_summary}；驳回={RISK_IDS['驳回']}。
- 合同要件：齐全{CNT_CONTRACT[4]}、缺项{CNT_CONTRACT[3]}；缺项要件={ {k: v for k, v in CONTRACT_MISSING_IDS.items() if v} }。
- 会签：{sign_summary}；流转：{flow_summary}。
- 准入：{admit_summary}；主因={reason_summary}。
- 层级：{level_summary}；包内{len(PKG_CREATORS)}人={pkg_level_summary}。
- 审批包：{len(PKG_CREATORS)}人，预算{float(PKG_BUDGET):,.2f}元、GMV{float(PKG_GMV):,.2f}元、佣金{float(PKG_COMM):,.2f}元、ROI{float(PKG_ROI):.6f}；包级会签「{PKG_SIGN_VERDICT}」（待补{SIGN_DEFECT_PENDING}/反对{SIGN_DEFECT_REJECT}/含条件{SIGN_CONDITIONAL}/同意{SIGN_COMPLETE}）。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_达人合作审批规则与口径.xlsx、附件02_达人候选基础信息.xlsx、附件03_达人风险与历史记录.xlsx、附件04_合作商务报价与合同要件.xlsx、附件05_法务财务品牌会签意见.xlsx
- deliverables/：达人合作审批申请包.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
    "tid": TID,
    "generated_date": TODAY,
    "festival": FESTIVAL,
    "apply_date": APPLY_DATE.isoformat(),
    "activity_start": ACT_START.isoformat(),
    "activity_end": ACT_END.isoformat(),
    "rules": {
        "violation_reject_count": VIOLATION_REJECT,
        "contract_min_months": CONTRACT_MIN_MONTHS,
        "pay_min_nodes": PAY_MIN_NODES,
        "roi_gate": float(ROI_GATE),
        "level3_budget": LEVEL3_BUDGET,
        "level2_budget": LEVEL2_BUDGET,
        "exclusive_l3": EXCLUSIVE_L3,
        "valid_entities": VALID_ENTITIES,
        "valid_exclusivity": VALID_EXCLUSIVITY,
    },
    "closure_differences": {
        "creator_count": len(CREATORS) - (CNT_ADMIT["入选"] + CNT_ADMIT["不入选"]),
        "flow_total": sum(CNT_FLOW.values()) - len(CREATORS),
        "level_total": sum(CNT_LEVEL.values()) - len(CREATORS),
        "pkg_budget_reconcile": 0.0,
    },
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
    "stats": "tmp/stats.json",
    "creators": len(CREATORS),
    "selected": CNT_ADMIT["入选"],
    "pkg_count": len(PKG_CREATORS),
    "pkg_budget": float(PKG_BUDGET),
    "pkg_roi": float(PKG_ROI),
    "risk": stats["risk_result_counts"],
    "admission": stats["admission_counts"],
    "flow": stats["flow_counts"],
}, ensure_ascii=False))
