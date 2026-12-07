#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037446717968164 食品接触奶瓶套装宣称证据核验与双币种批次费用。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, timedelta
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
TID = "7709037446717968164"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE, CAMPAIGN = date(2026, 11, 20), date(2026, 11, 27)
FX, WARN_DAYS = Decimal("8.2465"), 90
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL): os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def cny(eur): return money(D(eur) * FX)
def dt(s): return date.fromisoformat(s)
BATCH_ROWS = [
 ("B2601","BB-BT240","BT240","PP","2026-01-15"),("B2602","BB-BT240S","BT240S","PP","2026-02-18"),
 ("B2603","BB-BT260","BT260","PP","2026-03-12"),("B2604","BB-BT260","BT260","PP","2024-10-07"),
 ("B2605","BB-BT300","BT300","PP","2025-03-20"),("B2606","BB-BT320","BT320","PP","2025-05-15")]
# report, batch, sku, model, material, market, test type, scope, issued, valid days, cert, EUR, standard
REPORT_ROWS = [
 ("R-01","B2601","BB-BT240","BT240","PP","US","材质安全","完整","2026-03-10",540,"C-01",186.40,"STD-FDA-FCS"),
 ("R-02","B2601","BB-BT240","BT240","PP","US","密封防漏","完整","2026-04-02",365,"C-01",142.75,"STD-PERF-02"),
 ("R-03","B2602","BB-BT240S","BT240S","PP","US","材质安全","完整","2026-05-11",540,"C-01",196.20,"STD-FDA-FCS"),
 ("R-04","B2602","BB-BT240S","BT240S","PP","US","耐温","完整","2026-05-20",365,"C-01",128.60,"STD-PERF-01"),
 ("R-05","B2603","BB-BT260","BT260","PP","US","材质安全","完整","2025-11-01",365,"C-01",188.90,"STD-FDA-FCS"),
 ("R-06","B2603","BB-BT260","BT260","PP","US","密封防漏","完整","2026-06-15",365,"C-01",145.30,"STD-PERF-02"),
 ("R-07","B2604","BB-BT260","BT260","PP","US","材质安全","完整","2024-09-01",540,"C-01",181.55,"STD-FDA-FCS"),
 ("R-08","B2604","BB-BT260","BT260","PP","US","认证","完整","2024-09-05",365,"C-01",96.40,"STD-CERT-01"),
 ("R-09","B2605","BB-BT300","BT300","PP","US","材质安全","完整","2026-01-15",730,"C-01",204.80,"STD-FDA-FCS"),
 ("R-10","B2605","BB-BT300","BT300","PP","US","易清洗","完整","2026-04-20",365,"C-01",88.25,"STD-PERF-03"),
 ("R-11","B2606","BB-BT320","BT320","PP","US","材质安全","完整","2026-02-01",730,"C-01",212.65,"STD-FDA-FCS"),
 ("R-12","B2606","BB-BT320","BT320","PP","US","耐温","完整","2026-04-05",365,"C-01",131.90,"STD-PERF-01"),
 ("R-13","B2601","BB-BT240","BT240","PP","US","材质安全","部分","2026-03-12",540,"C-02",174.35,"STD-FDA-FCS"),
 ("R-14","B2603","BB-BT260","BT260","PP","EU","材质安全","完整","2026-03-15",540,"C-01",203.10,"STD-EU-FCS"),
 ("R-15","B2602","BB-BT240S","BT240S","PP","US","认证","部分","2026-05-25",365,"C-02",147.80,"STD-CERT-01"),
 ("R-16","B2605","BB-BT300","BT300","PP","US","防漏","完整","2026-01-20",365,"C-01",139.20,"STD-PERF-02"),
 ("R-17","B2606","BB-BT320","BT320","PP","EU","认证","完整","2026-02-10",730,"C-01",102.60,"STD-EU-FCS"),
 ("R-18","B2603","BB-BT260","BT260","PP","US","设计尺寸","完整","2026-06-20",90,"C-01",64.75,"STD-DIM-01")]
# id, sku, batch, text, type, forbidden, std, report, cert, weight
CLAIM_ROWS = [
 ("C-01","BB-BT240","B2601","瓶身采用食品接触级PP，符合US食品接触材料要求","材质安全","否","STD-FDA-FCS","R-01","C-01",1),
 ("C-02","BB-BT240","B2601","奶瓶密封防漏性能符合内部PL-02测试要求","密封防漏","否","STD-PERF-02","R-02","C-01",2),
 ("C-03","BB-BT240S","B2602","瓶身材质符合US食品接触材料要求","材质安全","否","STD-FDA-FCS","R-03","C-01",1),
 ("C-04","BB-BT240S","B2602","奶瓶可经受100℃高温消毒，耐温性能符合PL-01","耐温","否","STD-PERF-01","R-04","C-01",2),
 ("C-05","BB-BT260","B2603","奶瓶密封防漏性能符合内部PL-02测试要求","密封防漏","否","STD-PERF-02","R-06","C-01",2),
 ("C-06","BB-BT300","B2605","瓶身材质符合US食品接触材料要求","材质安全","否","STD-FDA-FCS","R-09","C-01",2),
 ("C-07","BB-BT300","B2605","瓶身与奶嘴结构易清洗，符合内部PL-03要求","易清洗","否","STD-PERF-03","R-10","C-01",1),
 ("C-08","BB-BT320","B2606","瓶身材质符合US食品接触材料要求","材质安全","否","STD-FDA-FCS","R-11","C-01",2),
 ("C-09","BB-BT320","B2606","奶瓶可经受100℃高温消毒，耐温性能符合PL-01","耐温","否","STD-PERF-01","R-12","C-01",2),
 ("C-10","BB-BT240","B2601","PP瓶身与硅胶配件均经过食品接触检测","材质安全","否","STD-FDA-FCS","R-13","C-02",2),
 ("C-11","BB-BT240S","B2602","套装完成US食品接触合规审查","认证","否","STD-CERT-01","R-15","C-02",3),
 ("C-12","BB-BT240S","B2602","奶瓶密封防漏性能符合内部PL-02测试要求","密封防漏","否","STD-PERF-02","R-04","C-01",3),
 ("C-13","BB-BT260","B2603","瓶身材质符合US食品接触材料要求","材质安全","否","STD-FDA-FCS","R-05","C-01",3),
 ("C-14","BB-BT260","B2603","瓶身材质符合EU 1935/2004食品接触法规","材质安全","否","STD-EU-FCS","R-14","C-01",3),
 ("C-15","BB-BT260","B2603","容量刻度误差不超过2%","设计尺寸","否","STD-DIM-01","R-18","C-01",2),
 ("C-16","BB-BT260","B2604","B2604批次材质安全可继续用于黑五发布","材质安全","否","STD-FDA-FCS","R-07","C-01",4),
 ("C-17","BB-BT260","B2604","B2604批次具有有效US食品接触认证依据","认证","否","STD-CERT-01","R-08","C-01",4),
 ("C-18","BB-BT260","B2604","B2604批次密封防漏性能符合PL-02","密封防漏","否","STD-PERF-02","R-02","C-01",3),
 ("C-19","BB-BT300","B2605","奶瓶密封防漏性能符合PL-02","密封防漏","否","STD-PERF-02","R-16","C-01",3),
 ("C-20","BB-BT300","B2605","瓶身材质具有有效US食品接触认证依据","材质安全","否","STD-FDA-FCS","R-09","C-03",3),
 ("C-21","BB-BT320","B2606","奶瓶套装通过EU食品接触认证","认证","否","STD-EU-FCS","R-17","C-01",4),
 ("C-22","BB-BT240","B2601","100%安全无毒，宝宝绝对不过敏","绝对化","是","STD-PLAT-01","R-02","C-01",5),
 ("C-23","BB-BT240S","B2602","所有宝宝使用都绝不过敏","绝对化","是","STD-PLAT-01","R-03","C-01",5),
 ("C-24","BB-BT320","B2606","100%安全无毒，可绝对放心使用","绝对化","是","STD-PLAT-01","R-11","C-01",5)]
CERT_ROWS = [
 ("C-01","US食品接触符合性审查","PP/硅胶","US","有效","2027-12-31","覆盖材质与食品接触用途"),
 ("C-02","US食品接触符合性审查（组件范围受限）","PP","US","有效","2027-06-30","仅PP，不覆盖硅胶配件及整套用途"),
 ("C-03","US食品接触符合性审查（旧证）","PP","US","已失效","2026-10-31","未完成黑五前续证")]
STANDARD_ROWS = [
 ("STD-FDA-FCS","US食品接触材料要求","材质安全","报告型号/批次/材质/市场/范围匹配且双有效期有效","内部映射，提交前由法规团队复核"),
 ("STD-PERF-01","耐温性能PL-01","耐温","对应型号批次耐温项目完整报告","不得由材质报告替代"),
 ("STD-PERF-02","密封防漏PL-02","密封防漏","对应型号批次密封防漏项目完整报告","测试项目名称须一致"),
 ("STD-PERF-03","易清洗PL-03","易清洗","对应型号批次易清洗项目完整报告","不得由密封报告替代"),
 ("STD-DIM-01","容量刻度尺寸公差","设计尺寸","对应型号批次尺寸检测完整报告","误差阈值以宣称文本为准"),
 ("STD-CERT-01","US食品接触认证审查","认证","有效US认证与对应报告范围一致","EU认证不能替代US认证"),
 ("STD-EU-FCS","EU食品接触法规","材质安全/认证","EU市场对应报告与认证","在Amazon US场景判超范围"),
 ("STD-PLAT-01","平台绝对化宣称禁令","绝对化","不得使用100%安全无毒/绝不过敏","检测报告不构成豁免")]
BATCHES = {}
for bid, sku, model, mat, prod in BATCH_ROWS:
    prod = dt(prod); expiry = prod + timedelta(days=730); days = (expiry-FREEZE).days
    BATCHES[bid] = dict(batch=bid,sku=sku,model=model,material=mat,produced=prod,expiry=expiry,days=days,status="有效" if days>0 else "已过期")
REPORTS = {}
for rid,bid,sku,model,mat,market,typ,scope,issued,valid,cert,eur,std in REPORT_ROWS:
    issued=dt(issued); expiry=issued+timedelta(days=valid); days=(expiry-FREEZE).days
    REPORTS[rid]=dict(report=rid,batch=bid,sku=sku,model=model,material=mat,market=market,type=typ,scope=scope,issued=issued,valid=valid,expiry=expiry,days=days,cert=cert,eur=money(eur),cny=cny(eur),std=std)
CERTS={r[0]:dict(id=r[0],name=r[1],material=r[2],market=r[3],status=r[4],valid_till=dt(r[5]),scope=r[6]) for r in CERT_ROWS}
FACTOR={"已证实":D("0"),"需补证":D("0.25"),"超范围":D("0.60"),"禁用宣称":D("1")}
ACTION={"已证实":"保留宣称并归档证据","需补证":"补证/复检；必要时冻结批次","超范围":"更换对应报告或补测后复审","禁用宣称":"删除/改稿，不得以报告豁免"}
CLAIMS=[]
for cid,sku,bid,text,typ,banned,std,rid,cert,weight in CLAIM_ROWS:
    r,b=REPORTS[rid],BATCHES[bid]
    matches=[r["model"]==b["model"],r["batch"]==bid,r["material"]==b["material"],r["market"]=="US",r["type"]==typ]
    if banned=="是": result="禁用宣称"
    elif not all(matches): result="超范围"
    elif r["scope"]!="完整" or CERTS[cert]["status"]!="有效" or r["days"]<=WARN_DAYS or b["days"]<=WARN_DAYS: result="需补证"
    else: result="已证实"
    CLAIMS.append(dict(id=cid,sku=sku,batch=bid,text=text,type=typ,banned=banned,std=std,report=rid,cert=cert,weight=weight,matches=matches,result=result,eur=r["eur"],cny=r["cny"],factor=FACTOR[result],risk=D(weight)*FACTOR[result],action=ACTION[result]))
CNT=Counter(c["result"] for c in CLAIMS)
WEIGHT=sum(c["weight"] for c in CLAIMS)
RISK=sum((c["risk"] for c in CLAIMS),D(0))
RISK_SCORE=money(RISK/D(WEIGHT)*100)
UNIQUE_EUR=sum((r["eur"] for r in REPORTS.values()),D(0)); UNIQUE_CNY=sum((r["cny"] for r in REPORTS.values()),D(0))
CAND_EUR=sum((c["eur"] for c in CLAIMS),D(0)); CAND_CNY=sum((c["cny"] for c in CLAIMS),D(0))
REF_CNT=Counter(c["report"] for c in CLAIMS)
EXTRA_CNT=sum(n-1 for n in REF_CNT.values() if n>1)
EXTRA_EUR=sum((REPORTS[r]["eur"]*(n-1) for r,n in REF_CNT.items() if n>1),D(0))
EXTRA_CNY=sum((REPORTS[r]["cny"]*(n-1) for r,n in REF_CNT.items() if n>1),D(0))
assert len(CLAIMS)==24 and len(REPORTS)==18 and len(BATCHES)==6
assert CNT=={"已证实":9,"需补证":7,"超范围":5,"禁用宣称":3}, CNT
assert CAND_EUR-EXTRA_EUR==UNIQUE_EUR and CAND_CNY-EXTRA_CNY==UNIQUE_CNY
assert BATCHES["B2604"]["expiry"]==date(2026,10,7)
STATUS_ORDER=["已证实","需补证","超范围","禁用宣称"]
PCT_VALUES=[D(CNT[s])/D(len(CLAIMS)) for s in STATUS_ORDER]
PCT_MEAN=sum(PCT_VALUES,D(0))/D(len(PCT_VALUES))
PCT_STDEV=(sum(((p-PCT_MEAN)**2 for p in PCT_VALUES),D(0))/D(len(PCT_VALUES)-1)).sqrt()
# ---------- workbook helpers ----------
HDR=PatternFill("solid",fgColor="1F4E78"); HF=Font(color="FFFFFF",bold=True,size=10)
TF=Font(bold=True,size=12,color="1F4E78"); NF=Font(italic=True,size=9,color="595959")
CACHE={}; EXPECT={}; NUM2='0.00'; PCT6='0.000000%'; INT='#,##0'
def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c=ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value=val[0]; key=(ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key]=val[1]; EXPECT[key]=val[1]
    else: c.value=val
    if fmt: c.number_format=fmt
    if bold: c.font=HF if fill else Font(bold=True)
    if fill: c.fill=fill
    c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c
def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws=wb.create_sheet(name) if wb.sheetnames!=["Sheet"] or wb.active.title!="Sheet" else wb.active
    if ws.title=="Sheet": ws.title=name
    ws.cell(1,1,title).font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height=32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1); ws.freeze_panes="A4"
    return ws
def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; rn="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z: files={n:z.read(n) for n in z.namelist()}
    wr=ET.fromstring(files["xl/workbook.xml"]); rel=ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets={}
    for e in rel:
        raw=e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]]=raw if raw.startswith("xl/") else "xl/"+raw
    sm={e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile={}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord]=v
    for fn,vals in byfile.items():
        root=ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v=vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"]="str"
            else: c.attrib.pop("t",None)
            ve=c.find(f"{{{ns}}}v")
            if ve is None: ve=ET.SubElement(c,f"{{{ns}}}v")
            ve.text=str(v) if isinstance(v,str) else repr(float(v))
        files[fn]=ET.tostring(root,encoding="utf-8",xml_declaration=True)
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
    quantum=Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value==criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i]==criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value==criteria),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0]==key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i<len(expr):
        ch=expr[i]
        if ch=='"':
            if in_string and i+1<len(expr) and expr[i+1]=='"': i+=2; continue
            in_string=not in_string
        elif not in_string:
            if ch=='(': depth+=1
            elif ch==')': depth-=1
            elif ch=='&' and depth==0: parts.append(expr[start:i]); start=i+1
        i+=1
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
        if isinstance(raw,date): return float(to_excel(raw))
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
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,'SUMIF':xsumif,
         'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,'ABS':abs,'VLOOKUP':xvlookup}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys==expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got!=expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff>1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error
# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审核任务书",f"{ENTITY} · 黑五奶瓶套装宣称核验任务书",["项目","内容"],[
 ["审核主体",f"{COMPANY}（品牌：{ENTITY}）"],["平台与节点","Amazon US；黑五释放窗口2026-11-27"],["冻结时点","2026-11-20 09:00"],["对象","5个SKU、6个批次、24条待发布宣称"],
 ["证据台账","18份检测报告；报告/批次双有效期"],["交付物","黑五奶瓶套装宣称核验与批次费用报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]], [26,112])
sheet_table(wb,"判定规则",f"{ENTITY} · 判定规则CL-01~08",["规则","项目","执行口径"],[
 ["CL-01","禁用优先","禁用标记命中即判禁用宣称；检测报告不构成豁免"],["CL-02","范围匹配","报告型号/批次/材质/US市场/测试项目任一不匹配即超范围"],["CL-03","报告缺失","无候选报告即超范围，不得继承同型号其他批次"],
 ["CL-04","双有效期","报告到期=出具日+有效天数；批次到期=生产日+730天；按冻结日计算剩余"],["CL-05","范围完整","仅部分组件或部分用途覆盖判需补证"],["CL-06","认证状态","认证失效判需补证；EU认证不能替代US认证"],
 ["CL-07","临期预警","报告或批次剩余≤90天判需补证；失效同样阻断"],["CL-08","费用归集","候选费用按条审计；采购预算按唯一报告编号归集"]],[12,18,100])
sheet_table(wb,"风险与动作",f"{ENTITY} · 风险因子与执行动作",["结论","风险因子","严重度权重","执行动作"],[
 [k,float(FACTOR[k]),"1~5，禁用通常为5",ACTION[k]] for k in ["已证实","需补证","超范围","禁用宣称"]],[18,14,22,66],{2:NUM2},
 ["加权风险分=Σ(严重度权重×风险因子)/Σ严重度权重×100，保留2位；四类占比分母为全部24条。"])
wb.save(os.path.join(ATT,"附件01_审核任务书与判定规则.xlsx"))
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商品宣称清单",f"{ENTITY} · 24条待发布宣称清单",["宣称ID","SKU","批次","宣称文本","宣称类型","禁用标记","适用标准","候选报告","认证ID","严重度权重"],CLAIM_ROWS,[12,16,12,64,14,12,18,12,12,12],{10:INT})
sheet_table(wb,"字段口径",f"{ENTITY} · 宣称字段口径",["字段","说明"],[
 ["候选报告","审核入口索引，不代表已证明该宣称"],["禁用标记","是=平台绝对化宣称禁令命中，优先于证据匹配"],["严重度权重","1低/2中/3高/4重大/5禁用；用于加权风险"],["适用标准","内部规则映射，不替代法规团队最终意见"]],[20,100])
wb.save(os.path.join(ATT,"附件02_商品宣称清单.xlsx"))
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"检测报告台账",f"{ENTITY} · 18份检测报告台账",["报告编号","批次","SKU","型号","材质","市场","测试项目","范围","出具日","有效天数","到期日","剩余天数","认证ID","EUR费用","适用标准"],
 [[r["report"],r["batch"],r["sku"],r["model"],r["material"],r["market"],r["type"],r["scope"],r["issued"],r["valid"],r["expiry"],r["days"],r["cert"],float(r["eur"]),r["std"]] for r in REPORTS.values()],
 [12,12,16,12,10,10,14,10,14,12,14,12,12,14,18],{9:"yyyy-mm-dd",10:INT,11:"yyyy-mm-dd",12:INT,14:NUM2})
sheet_table(wb,"批次台账",f"{ENTITY} · 6个批次双有效期台账",["批次","SKU","型号","材质","生产日","有效天数","到期日","剩余天数","状态"],
 [[b["batch"],b["sku"],b["model"],b["material"],b["produced"],730,b["expiry"],b["days"],b["status"]] for b in BATCHES.values()],
 [12,16,12,10,14,12,14,12,12],{5:"yyyy-mm-dd",6:INT,7:"yyyy-mm-dd",8:INT})
sheet_table(wb,"证据边界",f"{ENTITY} · 证据边界说明",["边界","要求"],[
 ["型号","必须与批次型号一致，BT240不能替代BT240S"],["批次","同型号不同批次不得自动继承"],["材质","PP报告不自动覆盖硅胶配件"],["市场","EU报告在US场景不构成依据"],["测试项目","材质、耐温、密封、易清洗、尺寸不得互相替代"],["范围","部分组件/用途须补齐"]],[18,100])
wb.save(os.path.join(ATT,"附件03_检测报告与批次台账.xlsx"))
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"认证台账",f"{ENTITY} · 认证状态台账",["认证ID","认证名称","适用材质","市场","状态","有效期至","范围说明"],
 [[c["id"],c["name"],c["material"],c["market"],c["status"],c["valid_till"],c["scope"]] for c in CERTS.values()],[12,34,16,10,12,14,54],{6:"yyyy-mm-dd"})
sheet_table(wb,"适用标准",f"{ENTITY} · 宣称与标准映射",["标准ID","规则名称","适用宣称类型","证据要求","边界说明"],STANDARD_ROWS,[18,30,20,68,50])
sheet_table(wb,"禁用表述",f"{ENTITY} · 平台禁用宣称示例",["类型","示例","处理"],[
 ["绝对化安全","100%安全无毒/绝对放心","删除或改为可验证的材质与测试事实"],["绝对化过敏","所有宝宝绝不过敏","删除；不得以检测报告豁免"],["市场错配","US Listing引用EU认证","判超范围，更换US证据"]],[18,42,70])
wb.save(os.path.join(ATT,"附件04_认证与适用标准映射.xlsx"))
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"费用与汇率",f"{ENTITY} · 逐报告费用与汇率",["报告编号","EUR费用","CNY费用","主批次","汇率"],
 [[rid,float(r["eur"]),float(r["cny"]),r["batch"],float(FX)] for rid,r in REPORTS.items()],[14,16,16,14,14],{2:NUM2,3:NUM2,5:"0.0000"},
 ["汇率固定1 EUR=8.2465 CNY；逐报告CNY=ROUND(EUR×汇率,2)，Decimal+ROUND_HALF_UP。"])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计与勾稽口径",["项目","口径","闭合要求"],[
 ["宣称结论","已证实/需补证/超范围/禁用宣称","四类合计24"],["严重度权重","逐条权重求和","明细=分布=输入"],["候选费用","逐条引用报告费用","允许重复，仅用于审计"],["唯一预算","18份报告各计一次","候选费用-额外候选费用=唯一预算"],["批次费用","报告按主批次归集","6批次合计=唯一预算"],["百分比","数量/24","0.000000%"],["加权风险","Σ权重×因子/Σ权重×100","保留2位"]],[20,64,58])
wb.save(os.path.join(ATT,"附件05_检测费用汇率与统计口径.xlsx"))
# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审核结论总览"
ws.cell(1,1,f"{ENTITY} · 黑五奶瓶套装宣称核验与批次费用报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [(3,"冻结日",FREEZE,"yyyy-mm-dd"),(4,"黑五释放日",CAMPAIGN,"yyyy-mm-dd"),(5,"EUR/CNY汇率",float(FX),"0.0000"),(6,"临期预警天数",WARN_DAYS,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结论","依据"],1): put(ws,8,j,h,bold=True,fill=HDR)
overview=[
 ["宣称核验",("=COUNTA('宣称逐条核验'!A4:A27)",24),"24条待发布宣称"],
 ["检测报告",("=COUNTA('审核说明'!A15:A32)",18),"唯一报告编号"],
 ["批次",("=COUNTA('批次有效期与费用'!A4:A9)",6),"双有效期台账"],
 ["结论分布",("='结论分布与风险'!A4&\" \"&'结论分布与风险'!B4&\" / \"&'结论分布与风险'!A5&\" \"&'结论分布与风险'!B5&\" / \"&'结论分布与风险'!A6&\" \"&'结论分布与风险'!B6&\" / \"&'结论分布与风险'!A7&\" \"&'结论分布与风险'!B7","已证实 9 / 需补证 7 / 超范围 5 / 禁用宣称 3"),"四类合计24"],
 ["加权风险分",("='结论分布与风险'!B10",float(RISK_SCORE)),"严重度加权，0~100"],
 ["唯一报告预算EUR",("='批次有效期与费用'!J10",float(UNIQUE_EUR)),"18份报告去重"],
 ["唯一报告预算CNY",("='批次有效期与费用'!K10",float(UNIQUE_CNY)),"逐报告ROUND后汇总"],
 ["B2604处置","批次已到期，冻结放行并补测/续证","到期日2026-10-07"],
 ["禁用处置","C-22/C-23/C-24删除或改稿","不得以报告豁免"]]
for i,row in enumerate(overview,9):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(NUM2 if i in (13,14,15) and j==2 else None))
autowidth(ws,[24,72,42]); wrap_all(ws,1)
# claim detail: report snapshot is on 审核说明 rows15:32, cert rows36:38
ws=wb.create_sheet("宣称逐条核验")
headers=["宣称ID","SKU","批次","宣称文本","宣称类型","候选报告","认证ID","适用标准","禁用标记","严重度权重","报告型号","批次型号","型号匹配","报告批次","批次匹配","材质匹配","报告市场","报告项目","检测范围","报告到期","报告剩余天数","认证状态","批次到期","批次剩余天数","批次状态","最终结论","候选EUR","候选CNY","风险因子","加权风险点","执行动作"]
ws.cell(1,1,f"{ENTITY} · 24条宣称逐条证据匹配").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
RR="'审核说明'!$A$15:$N$32"; CR="'审核说明'!$A$36:$G$38"; BR="'批次有效期与费用'!$A$4:$H$9"
for row,c in enumerate(CLAIMS,4):
    r=REPORTS[c["report"]]; b=BATCHES[c["batch"]]
    base=[c["id"],c["sku"],c["batch"],c["text"],c["type"],c["report"],c["cert"],c["std"],c["banned"],c["weight"]]
    for j,v in enumerate(base,1): put(ws,row,j,v,fmt=INT if j==10 else None)
    forms=[
     (11,f'=IFERROR(VLOOKUP(F{row},{RR},3,FALSE),"")',r["model"]),
     (12,f'=IFERROR(VLOOKUP(C{row},{BR},3,FALSE),"")',b["model"]),
     (13,f'=IF(K{row}=L{row},"匹配","不匹配")',"匹配" if c["matches"][0] else "不匹配"),
     (14,f'=IFERROR(VLOOKUP(F{row},{RR},2,FALSE),"")',r["batch"]),
     (15,f'=IF(N{row}=C{row},"匹配","不匹配")',"匹配" if c["matches"][1] else "不匹配"),
     (16,f'=IF(IFERROR(VLOOKUP(F{row},{RR},4,FALSE),"")=IFERROR(VLOOKUP(C{row},{BR},4,FALSE),""),"匹配","不匹配")',"匹配" if c["matches"][2] else "不匹配"),
     (17,f'=IFERROR(VLOOKUP(F{row},{RR},5,FALSE),"")',r["market"]),
     (18,f'=IFERROR(VLOOKUP(F{row},{RR},6,FALSE),"")',r["type"]),
     (19,f'=IFERROR(VLOOKUP(F{row},{RR},7,FALSE),"")',r["scope"]),
     (20,f'=IFERROR(VLOOKUP(F{row},{RR},8,FALSE),"")',to_excel(r["expiry"])),
     (21,f'=IFERROR(VLOOKUP(F{row},{RR},9,FALSE),-999)',r["days"]),
     (22,f'=IFERROR(VLOOKUP(G{row},{CR},5,FALSE),"缺失")',CERTS[c["cert"]]["status"]),
     (23,f'=IFERROR(VLOOKUP(C{row},{BR},6,FALSE),"")',to_excel(b["expiry"])),
     (24,f'=IFERROR(VLOOKUP(C{row},{BR},7,FALSE),-999)',b["days"]),
     (25,f'=IFERROR(VLOOKUP(C{row},{BR},8,FALSE),"缺失")',b["status"]),
     (26,f'=IF(I{row}="是","禁用宣称",IF(OR(M{row}<>"匹配",O{row}<>"匹配",P{row}<>"匹配",Q{row}<>"US",R{row}<>E{row}),"超范围",IF(OR(S{row}<>"完整",U{row}<=\'审核结论总览\'!$B$6,V{row}<>"有效",X{row}<=\'审核结论总览\'!$B$6),"需补证","已证实")))',c["result"]),
     (27,f'=IFERROR(VLOOKUP(F{row},{RR},11,FALSE),0)',float(r["eur"])),
     (28,f'=ROUND(AA{row}*\'审核结论总览\'!$B$5,2)',float(c["cny"])),
     (29,f'=IF(Z{row}="已证实",0,IF(Z{row}="需补证",0.25,IF(Z{row}="超范围",0.6,1)))',float(c["factor"])),
     (30,f'=J{row}*AC{row}',float(c["risk"])),
     (31,f'=IF(Z{row}="已证实","保留宣称并归档证据",IF(Z{row}="需补证","补证/复检；必要时冻结批次",IF(Z{row}="超范围","更换对应报告或补测后复审","删除/改稿，不得以报告豁免")))',c["action"])]
    for col,f,v in forms: put(ws,row,col,(f,v),fmt=("yyyy-mm-dd" if col in (20,23) else INT if col in (21,24) else NUM2 if col in (27,28,29,30) else None))
autowidth(ws,[12,16,12,60,14,12,12,18,12,12,12,12,12,12,12,12,12,14,12,14,12,12,14,12,12,14,14,14,12,14,42]); wrap_all(ws,1); ws.freeze_panes="A4"
# batch sheet
ws=wb.create_sheet("批次有效期与费用")
bh=["批次","SKU","型号","材质","生产日","到期日","剩余天数","状态","报告数","唯一EUR","唯一CNY","宣称数","已证实","需补证","超范围","禁用","批次动作"]
ws.cell(1,1,f"{ENTITY} · 批次双有效期与唯一报告费用").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,b in enumerate(BATCHES.values(),4):
    reps=[r for r in REPORTS.values() if r["batch"]==b["batch"]]; cs=[c for c in CLAIMS if c["batch"]==b["batch"]]
    eur=sum((r["eur"] for r in reps),D(0)); ccny=sum((r["cny"] for r in reps),D(0)); bc=Counter(c["result"] for c in cs)
    vals=[b["batch"],b["sku"],b["model"],b["material"],b["produced"],(f"=E{row}+730",to_excel(b["expiry"])),(f"=F{row}-'审核结论总览'!$B$3",b["days"]),(f'=IF(G{row}>0,"有效","已过期")',b["status"]),
     (f"=COUNTIF('审核说明'!$B$15:$B$32,A{row})",len(reps)),(f"=SUMIF('审核说明'!$B$15:$B$32,A{row},'审核说明'!$K$15:$K$32)",float(eur)),(f"=SUMIF('审核说明'!$B$15:$B$32,A{row},'审核说明'!$L$15:$L$32)",float(ccny)),
     (f"=COUNTIF('宣称逐条核验'!$C$4:$C$27,A{row})",len(cs))]
    vals += [(f'=COUNTIFS(\'宣称逐条核验\'!$C$4:$C$27,A{row},\'宣称逐条核验\'!$Z$4:$Z$27,"{s}")',bc[s]) for s in ["已证实","需补证","超范围","禁用宣称"]]
    vals += [(f'=IF(H{row}="已过期","冻结批次；补测续证后复审","按逐条结论放行或补证")',"冻结批次；补测续证后复审" if b["days"]<=0 else "按逐条结论放行或补证")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=("yyyy-mm-dd" if j in (5,6) else NUM2 if j in (10,11) else INT if 7<=j<=16 else None))
put(ws,10,1,"合计",bold=True)
for col,val in [(9,18),(10,float(UNIQUE_EUR)),(11,float(UNIQUE_CNY)),(12,24),(13,9),(14,7),(15,5),(16,3)]:
    letter=get_column_letter(col); put(ws,10,col,(f"=SUM({letter}4:{letter}9)",val),fmt=NUM2 if col in (10,11) else INT,bold=True)
autowidth(ws,[12,16,12,10,14,14,12,12,12,14,14,12,12,12,12,12,44]); wrap_all(ws,1)
# distribution
ws=wb.create_sheet("结论分布与风险")
dh=["结论","数量","占比","严重度权重","加权风险点","风险因子","候选EUR","候选CNY","执行动作"]
ws.cell(1,1,f"{ENTITY} · 四类结论分布与加权风险").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,status in enumerate(["已证实","需补证","超范围","禁用宣称"],4):
    cs=[c for c in CLAIMS if c["result"]==status]; eur=sum((c["eur"] for c in cs),D(0)); cnyv=sum((c["cny"] for c in cs),D(0))
    vals=[status,(f'=COUNTIF(\'宣称逐条核验\'!$Z$4:$Z$27,A{row})',len(cs)),(f"=B{row}/24",len(cs)/24),(f'=SUMIF(\'宣称逐条核验\'!$Z$4:$Z$27,A{row},\'宣称逐条核验\'!$J$4:$J$27)',sum(c["weight"] for c in cs)),
     (f'=SUMIF(\'宣称逐条核验\'!$Z$4:$Z$27,A{row},\'宣称逐条核验\'!$AD$4:$AD$27)',float(sum((c["risk"] for c in cs),D(0)))),float(FACTOR[status]),
     (f'=SUMIF(\'宣称逐条核验\'!$Z$4:$Z$27,A{row},\'宣称逐条核验\'!$AA$4:$AA$27)',float(eur)),(f'=SUMIF(\'宣称逐条核验\'!$Z$4:$Z$27,A{row},\'宣称逐条核验\'!$AB$4:$AB$27)',float(cnyv)),ACTION[status]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else NUM2 if j in (5,6,7,8) else INT if j in (2,4) else None)
put(ws,8,1,"合计",bold=True)
for col,val in [(2,24),(3,1.0),(4,WEIGHT),(5,float(RISK)),(7,float(CAND_EUR)),(8,float(CAND_CNY))]:
    L=get_column_letter(col); put(ws,8,col,(f"=SUM({L}4:{L}7)",val),fmt=PCT6 if col==3 else NUM2 if col in (5,7,8) else INT,bold=True)
put(ws,10,1,"加权风险分",bold=True); put(ws,10,2,("=ROUND(E8/D8*100,2)",float(RISK_SCORE)),fmt=NUM2)
put(ws,12,1,"结论占比样本标准差",bold=True); put(ws,12,2,("=_xlfn.STDEV.S(C4:C7)",float(PCT_STDEV)),fmt=PCT6)
put(ws,13,1,"批次剩余天数最小值",bold=True); put(ws,13,2,("=MIN('批次有效期与费用'!G4:G9)",min(b["days"] for b in BATCHES.values())),fmt=INT)
put(ws,14,1,"批次剩余天数最大值",bold=True); put(ws,14,2,("=MAX('批次有效期与费用'!G4:G9)",max(b["days"] for b in BATCHES.values())),fmt=INT)
put(ws,15,1,"批次剩余天数均值",bold=True); put(ws,15,2,("=AVERAGE('批次有效期与费用'!G4:G9)",sum(b["days"] for b in BATCHES.values())/6),fmt="0.000000")
autowidth(ws,[26,14,16,16,16,14,16,16,48]); wrap_all(ws,1)
# checks
ws=wb.create_sheet("费用与勾稽校验")
ch=["校验项","左侧值","右侧值","差异","结果","口径说明"]
ws.cell(1,1,f"{ENTITY} · 计数、费用与勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("宣称数","=COUNTA('宣称逐条核验'!A4:A27)",24,"=24",24,"24条全覆盖"),
 ("报告数","=COUNTA('审核说明'!A15:A32)",18,"=18",18,"唯一报告编号"),
 ("批次数","=COUNTA('批次有效期与费用'!A4:A9)",6,"=6",6,"6批次全覆盖"),
 ("结论合计","=SUM('结论分布与风险'!B4:B7)",24,"=24",24,"四类互斥且全覆盖"),
 ("严重度权重","='结论分布与风险'!D8",WEIGHT,"=SUM('宣称逐条核验'!J4:J27)",WEIGHT,"分布=明细"),
 ("加权风险点","='结论分布与风险'!E8",float(RISK),"=SUM('宣称逐条核验'!AD4:AD27)",float(RISK),"分布=明细"),
 ("禁用宣称数",'=COUNTIF(\'宣称逐条核验\'!Z4:Z27,"禁用宣称")',3,"=3",3,"C-22/C-23/C-24"),
 ("候选EUR","=SUM('宣称逐条核验'!AA4:AA27)",float(CAND_EUR),"='结论分布与风险'!G8",float(CAND_EUR),"逐条候选=分布"),
 ("候选CNY","=SUM('宣称逐条核验'!AB4:AB27)",float(CAND_CNY),"='结论分布与风险'!H8",float(CAND_CNY),"逐条候选=分布"),
 ("额外候选EUR","='结论分布与风险'!G8-'批次有效期与费用'!J10",float(EXTRA_EUR),f"={EXTRA_EUR}",float(EXTRA_EUR),"重复/跨批次候选不重复采购"),
 ("额外候选CNY","='结论分布与风险'!H8-'批次有效期与费用'!K10",float(EXTRA_CNY),f"={EXTRA_CNY}",float(EXTRA_CNY),"重复/跨批次候选不重复采购"),
 ("候选桥接EUR","='结论分布与风险'!G8-B13",float(UNIQUE_EUR),"='批次有效期与费用'!J10",float(UNIQUE_EUR),"候选-额外=唯一预算"),
 ("批次EUR","='批次有效期与费用'!J10",float(UNIQUE_EUR),"=SUM('审核说明'!K15:K32)",float(UNIQUE_EUR),"批次合计=报告台账"),
 ("批次CNY","='批次有效期与费用'!K10",float(UNIQUE_CNY),"=SUM('审核说明'!L15:L32)",float(UNIQUE_CNY),"逐报告ROUND后汇总"),
 ("预算CNY","='结论分布与风险'!H8-B14",float(UNIQUE_CNY),"='批次有效期与费用'!K10",float(UNIQUE_CNY),"候选CNY桥接=预算"),
 ("批次报告数","=SUM('批次有效期与费用'!I4:I9)",18,"=COUNTA('审核说明'!A15:A32)",18,"报告主批次归集闭合")]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[24,20,20,14,12,56]); wrap_all(ws,1)
# action queue
ws=wb.create_sheet("补证与禁用清单")
ah=["宣称ID","批次","最终结论","执行动作","候选报告","适用标准"]
ws.cell(1,1,f"{ENTITY} · 补证、超范围与禁用执行队列").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
queue=[(i+4,c) for i,c in enumerate(CLAIMS) if c["result"]!="已证实"]
for row,(src,c) in enumerate(queue,4):
    vals=[(f"='宣称逐条核验'!A{src}",c["id"]),(f"='宣称逐条核验'!C{src}",c["batch"]),(f"='宣称逐条核验'!Z{src}",c["result"]),(f"='宣称逐条核验'!AE{src}",c["action"]),(f"='宣称逐条核验'!F{src}",c["report"]),(f"='宣称逐条核验'!H{src}",c["std"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,20,1,"队列条数",bold=True); put(ws,20,2,("=COUNTA(A4:A18)",len(queue)),fmt=INT,bold=True)
autowidth(ws,[14,12,16,48,14,20]); wrap_all(ws,1)
# notes and source snapshots used by formulas
ws=wb.create_sheet("审核说明")
ws.cell(1,1,f"{ENTITY} · 审核说明与证据快照").font=TF; ws.merge_cells("A1:N1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[("优先级","禁用→超范围→需补证→已证实"),("双有效期","报告与批次均须有效；剩余≤90天补证预警"),("范围边界","型号/批次/材质/US市场/测试项目须同时匹配"),("费用","候选费按条审计；预算按唯一报告编号归集"),("舍入","Decimal+ROUND_HALF_UP；CNY逐报告保留2位"),("比例","数量/24，格式0.000000%"),("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),("报告快照","以下18行是附件03的只读审计快照")]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
rh=["报告编号","批次","型号","材质","市场","测试项目","范围","到期日","剩余天数","认证ID","EUR","CNY","标准","SKU"]
for j,h in enumerate(rh,1): put(ws,14,j,h,bold=True,fill=HDR)
for row,r in enumerate(REPORTS.values(),15):
    vals=[r["report"],r["batch"],r["model"],r["material"],r["market"],r["type"],r["scope"],r["expiry"],r["days"],r["cert"],float(r["eur"]),float(r["cny"]),r["std"],r["sku"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==8 else NUM2 if j in (11,12) else INT if j==9 else None)
for j,h in enumerate(["认证ID","认证名称","材质","市场","状态","有效期至","范围"],1): put(ws,35,j,h,bold=True,fill=HDR)
for row,c in enumerate(CERTS.values(),36):
    vals=[c["id"],c["name"],c["material"],c["market"],c["status"],c["valid_till"],c["scope"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==6 else None)
for j,h in enumerate(["标准ID","规则","适用类型","证据要求","边界"],1): put(ws,41,j,h,bold=True,fill=HDR)
for row,vals in enumerate(STANDARD_ROWS,42):
    for j,v in enumerate(vals,1): put(ws,row,j,v)
autowidth(ws,[22,44,14,12,12,16,16,16,14,14,14,14,20,18]); wrap_all(ws,1)
# save and independent readback
name="黑五奶瓶套装宣称核验与批次费用报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas==formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,(date,)): got=to_excel(got)
    ok=(got==exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp))<1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute the decision from read-back evidence fields, not from generation objects.
for row,c in enumerate(CLAIMS,4):
    s=wv["宣称逐条核验"]; banned=s.cell(row,9).value
    mismatch=any(s.cell(row,j).value!="匹配" for j in (13,15,16)) or s.cell(row,17).value!="US" or s.cell(row,18).value!=s.cell(row,5).value
    result="禁用宣称" if banned=="是" else "超范围" if mismatch else "需补证" if (s.cell(row,19).value!="完整" or s.cell(row,21).value<=WARN_DAYS or s.cell(row,22).value!="有效" or s.cell(row,24).value<=WARN_DAYS) else "已证实"
    assert result==s.cell(row,26).value,(row,result,s.cell(row,26).value)
    assert money(D(str(s.cell(row,27).value))*FX)==money(D(str(s.cell(row,28).value)))
    assert abs(s.cell(row,10).value*s.cell(row,29).value-s.cell(row,30).value)<1e-8
assert sum(wv["结论分布与风险"].cell(r,2).value for r in range(4,8))==24
assert all(wv["费用与勾稽校验"].cell(r,4).value==0 for r in range(4,20))
# XML cache presence
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached+=1
assert cached==formula_count,(cached,formula_count)
# ---------- stats, docs and forbidden-brand scan ----------
BATCH_SUMMARY={}
for b in BATCHES.values():
    reps=[r for r in REPORTS.values() if r["batch"]==b["batch"]]
    cs=[c for c in CLAIMS if c["batch"]==b["batch"]]
    bc=Counter(c["result"] for c in cs)
    beur=sum((r["eur"] for r in reps),D(0)); bcny=sum((r["cny"] for r in reps),D(0))
    BATCH_SUMMARY[b["batch"]]=dict(
        sku=b["sku"],model=b["model"],expiry=b["expiry"].isoformat(),remaining_days=b["days"],status=b["status"],
        report_count=len(reps),claim_count=len(cs),conclusion_counts={s:bc[s] for s in STATUS_ORDER},
        unique_eur=float(beur),unique_cny=float(bcny),
        action="冻结批次；补测续证后复审" if b["days"]<=0 else "按逐条结论放行或补证")
STATUS_STATS={}
for s in STATUS_ORDER:
    cs=[c for c in CLAIMS if c["result"]==s]
    STATUS_STATS[s]=dict(
        count=len(cs),ids=[c["id"] for c in cs],weight=sum(c["weight"] for c in cs),
        risk_points=float(sum((c["risk"] for c in cs),D(0))),
        candidate_eur=float(sum((c["eur"] for c in cs),D(0))),
        candidate_cny=float(sum((c["cny"] for c in cs),D(0))))
COUNT_DIFF=sum(CNT.values())-len(CLAIMS)
WEIGHT_DIFF=sum(STATUS_STATS[s]["weight"] for s in STATUS_ORDER)-WEIGHT
RISK_DIFF=sum((D(str(STATUS_STATS[s]["risk_points"])) for s in STATUS_ORDER),D(0))-RISK
CAND_EUR_DIFF=sum((D(str(STATUS_STATS[s]["candidate_eur"])) for s in STATUS_ORDER),D(0))-CAND_EUR
CAND_CNY_DIFF=sum((D(str(STATUS_STATS[s]["candidate_cny"])) for s in STATUS_ORDER),D(0))-CAND_CNY
BRIDGE_EUR_DIFF=CAND_EUR-EXTRA_EUR-UNIQUE_EUR
BRIDGE_CNY_DIFF=CAND_CNY-EXTRA_CNY-UNIQUE_CNY
BATCH_EUR_DIFF=sum((D(str(v["unique_eur"])) for v in BATCH_SUMMARY.values()),D(0))-UNIQUE_EUR
BATCH_CNY_DIFF=sum((D(str(v["unique_cny"])) for v in BATCH_SUMMARY.values()),D(0))-UNIQUE_CNY
BATCH_CLAIM_DIFF=sum(v["claim_count"] for v in BATCH_SUMMARY.values())-len(CLAIMS)
BATCH_REPORT_DIFF=sum(v["report_count"] for v in BATCH_SUMMARY.values())-len(REPORTS)
CLOSURE_DIFFS={
    "conclusion_count":COUNT_DIFF,"weight_total":WEIGHT_DIFF,"risk_points":RISK_DIFF,
    "candidate_eur_by_status":CAND_EUR_DIFF,"candidate_cny_by_status":CAND_CNY_DIFF,
    "candidate_to_unique_eur":BRIDGE_EUR_DIFF,"candidate_to_unique_cny":BRIDGE_CNY_DIFF,
    "batch_unique_eur":BATCH_EUR_DIFF,"batch_unique_cny":BATCH_CNY_DIFF,
    "batch_claim_count":BATCH_CLAIM_DIFF,"batch_report_count":BATCH_REPORT_DIFF}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS
claim_rate=D(CNT["已证实"])/D(len(CLAIMS))
claim_rate_pct=f"{float(claim_rate)*100:.6f}%"
WARNING_REPORTS=[r for r in REPORTS.values() if 0<r["days"]<=WARN_DAYS]
warning_report_text="、".join(f'{r["report"]}剩余{r["days"]}天' for r in WARNING_REPORTS) or "无"
TODAY=date.today().isoformat()
ids_text={s:"、".join(STATUS_STATS[s]["ids"]) for s in STATUS_ORDER}
ability_text="宣称证据匹配核验 \\|\\|\\| 宣称合规规则适用 \\|\\|\\| 违规与补证分类判定 \\|\\|\\| 证据有效期与范围核查 \\|\\|\\| 审核结论报告输出 [5/5]"
task_md=f'''---
title: 核验商品宣称依据 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商品宣称依据 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品内容与合规审核工作流 |
| 三级Skill | 核验商品宣称依据 |
| 对应岗位 | 商品内容专员、合规审核专员、内容运营专员、商品运营专员、Listing运营、跨境合规专员 |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 黑五前 Amazon US 食品接触类奶瓶套装宣称核验。冻结时点为2026-11-20 09:00，对象是{len(set(c["sku"] for c in CLAIMS))}个SKU、{len(BATCHES)}个批次、{len(CLAIMS)}条待发布宣称。任务链路为候选证据匹配→禁用优先→超范围→需补证→已证实→批次/费用联动。报告与批次双有效期同时控制放行，候选检测费用按报告编号去重后形成采购预算。

## 与同波其他题区隔

- 本题是Amazon US食品接触奶瓶套装的**单条宣称证据核验**，不是Amazon DE Listing批量文本审核，也不是TikTok短视频四触点审核。
- 判定对象是报告/认证/标准与具体宣称的适配，输出四类证据结论，不采用通过/修改后复审/拒绝三档。
- 市场为US，EU报告只能判超范围；同型号不同批次不得继承证据。
- 计算口径是报告与批次双有效期、≤{WARN_DAYS}天预警、EUR/CNY检测费用去重与严重度加权风险。
- 场景锚点为2026年黑五，不是大促招商资格、类目准入或标题/详情文案生成。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串由构建器补 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 待核验宣称：{len(CLAIMS)}条；检测报告：{len(REPORTS)}份；批次：{len(BATCHES)}个。
- 结论分布：已证实{CNT["已证实"]}、需补证{CNT["需补证"]}、超范围{CNT["超范围"]}、禁用宣称{CNT["禁用宣称"]}，合计{sum(CNT.values())}。
- 禁用：{ids_text["禁用宣称"]}；超范围：{ids_text["超范围"]}。
- 需补证：{ids_text["需补证"]}。
- 宣称证据有效率（已证实/全部宣称）：{claim_rate_pct}。
- B2604批次于{BATCHES["B2604"]["expiry"].isoformat()}到期；报告或批次剩余≤{WARN_DAYS}天触发补证预警。
- 报告预警：{sum(1 for r in REPORTS.values() if r["days"]<=0)}份已过期；正向剩余≤{WARN_DAYS}天为{warning_report_text}。
- 汇率：1 EUR={FX} CNY；候选费用EUR {CAND_EUR:.2f}/CNY {CAND_CNY:.2f}，额外候选EUR {EXTRA_EUR:.2f}/CNY {EXTRA_CNY:.2f}，唯一报告预算EUR {UNIQUE_EUR:.2f}/CNY {UNIQUE_CNY:.2f}。
- 采购预算桥接差：EUR {BRIDGE_EUR_DIFF:.2f}，CNY {BRIDGE_CNY_DIFF:.2f}；批次费用闭合差：EUR {BATCH_EUR_DIFF:.2f}，CNY {BATCH_CNY_DIFF:.2f}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_审核任务书与判定规则.xlsx、附件02_商品宣称清单.xlsx、附件03_检测报告与批次台账.xlsx、附件04_认证与适用标准映射.xlsx、附件05_检测费用汇率与统计口径.xlsx
- `deliverables/`（1）：黑五奶瓶套装宣称核验与批次费用报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)
doc_md=f'''---
title: 核验商品宣称依据 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商品宣称依据

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品内容与合规审核工作流 |
| 三级Skill | 核验商品宣称依据 |
| 场景 | 黑五前Amazon US食品接触类奶瓶套装宣称核验，四类结论、双有效期、EUR/CNY检测费用联动 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：宣称证据匹配核验、宣称合规规则适用、违规与补证分类判定、证据有效期与范围核查、审核结论报告输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-20 09:00；黑五释放日：2026-11-27。
- 对象：{len(set(c["sku"] for c in CLAIMS))}个SKU、{len(BATCHES)}个批次、{len(CLAIMS)}条宣称、{len(REPORTS)}份检测报告。
- 判定优先级：禁用宣称→超范围→需补证→已证实。
- 报告到期日=出具日+有效天数；批次到期日=生产日+批次有效天数；剩余≤{WARN_DAYS}天进入补证预警。
- 禁用宣称不得以检测报告豁免；EU报告不能证明Amazon US宣称；同型号不同批次不得自动继承。
- 采购预算按报告编号唯一归集，候选费用只用于审计和桥接。

## 与同波题目的实质区隔

本波T1是“核验商品宣称依据”唯一样题，没有同三级技能姊妹题。与相邻P1题的边界如下：

| 维度 | 本题 | T2：Amazon DE Listing审核 | T3：TikTok Shop UK短视频审核 |
|---|---|---|---|
| 审核对象 | 单条商品宣称与检测证据适配 | Listing静态文本批量审核 | 口播、字幕、画面、商品卡四触点 |
| 结论体系 | 已证实/需补证/超范围/禁用宣称 | 通过/修改后复审/拒绝 | 轻微瑕疵返修/高风险阻断/法务升级 |
| 核心证据 | 检测报告、认证、适用标准、批次 | 文案问题类型与证据等级 | 触点证据留痕 |
| 计算口径 | 双有效期、费用去重、严重度加权风险 | 48小时SLA与升级路径 | 触点风险与升级路径 |
| 市场 | Amazon US | Amazon DE | TikTok Shop UK |

## 关键数字（stats.json实算）

- 结论：已证实{CNT["已证实"]}、需补证{CNT["需补证"]}、超范围{CNT["超范围"]}、禁用宣称{CNT["禁用宣称"]}；合计{sum(CNT.values())}，闭合差{COUNT_DIFF}。
- 判例：已证实={ids_text["已证实"]}；需补证={ids_text["需补证"]}；超范围={ids_text["超范围"]}；禁用={ids_text["禁用宣称"]}。
- 宣称证据有效率（已证实/全部宣称）：{claim_rate_pct}。
- 严重度权重合计{WEIGHT}；加权风险点{RISK:.2f}；加权风险分{RISK_SCORE:.2f}。
- 费用：候选EUR {CAND_EUR:.2f}/CNY {CAND_CNY:.2f}；额外候选EUR {EXTRA_EUR:.2f}/CNY {EXTRA_CNY:.2f}；唯一报告预算EUR {UNIQUE_EUR:.2f}/CNY {UNIQUE_CNY:.2f}。
- 闭合差：候选桥接EUR {BRIDGE_EUR_DIFF:.2f}/CNY {BRIDGE_CNY_DIFF:.2f}；批次费用EUR {BATCH_EUR_DIFF:.2f}/CNY {BATCH_CNY_DIFF:.2f}。
- 批次：B2604到期日{BATCHES["B2604"]["expiry"].isoformat()}、剩余{BATCHES["B2604"]["days"]}天、状态{BATCHES["B2604"]["status"]}；其余批次按逐条证据结论执行。
- 报告预警：{sum(1 for r in REPORTS.values() if r["days"]<=0)}份已过期；正向剩余≤{WARN_DAYS}天为{warning_report_text}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_审核任务书与判定规则.xlsx、附件02_商品宣称清单.xlsx、附件03_检测报告与批次台账.xlsx、附件04_认证与适用标准映射.xlsx、附件05_检测费用汇率与统计口径.xlsx
- deliverables/：黑五奶瓶套装宣称核验与批次费用报告.xlsx（{len(wb.sheetnames)}表）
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
stats={
    "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"campaign_date":CAMPAIGN.isoformat(),"warn_days":WARN_DAYS,
    "claim_total":len(CLAIMS),"sku_total":len(set(c["sku"] for c in CLAIMS)),"report_total":len(REPORTS),"batch_total":len(BATCHES),
    "conclusion_counts":{s:CNT[s] for s in STATUS_ORDER},"conclusion_ids":{s:STATUS_STATS[s]["ids"] for s in STATUS_ORDER},
    "status_stats":STATUS_STATS,"claim_evidence_effective_count":CNT["已证实"],"claim_evidence_effective_rate":float(claim_rate),
    "claim_evidence_effective_rate_pct6":claim_rate_pct,"weight_total":WEIGHT,"risk_points_total":float(RISK),"risk_score":float(RISK_SCORE),
    "risk_factors":{s:float(FACTOR[s]) for s in STATUS_ORDER},"fx_eur_cny":float(FX),
    "candidate_fee_eur":float(CAND_EUR),"candidate_fee_cny":float(CAND_CNY),
    "extra_candidate_eur":float(EXTRA_EUR),"extra_candidate_cny":float(EXTRA_CNY),"extra_candidate_reference_count":EXTRA_CNT,
    "unique_report_budget_eur":float(UNIQUE_EUR),"unique_report_budget_cny":float(UNIQUE_CNY),
    "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
    "batch_summary":BATCH_SUMMARY,
    "batch_remaining_days_min":min(b["days"] for b in BATCHES.values()),"batch_remaining_days_max":max(b["days"] for b in BATCHES.values()),
    "batch_remaining_days_avg":sum(b["days"] for b in BATCHES.values())/len(BATCHES),
    "report_expired_count":sum(1 for r in REPORTS.values() if r["days"]<=0),
    "report_expired_ids":[r["report"] for r in REPORTS.values() if r["days"]<=0],
    "report_warning_positive_count":len(WARNING_REPORTS),
    "report_warning_positive_ids":[r["report"] for r in WARNING_REPORTS],
    "batch_expired_count":sum(1 for b in BATCHES.values() if b["days"]<=0),
    "cert_invalid_count":sum(1 for c in CERTS.values() if c["status"]!="有效"),
    "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
    "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
    "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
    "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","conclusions":stats["conclusion_counts"],"unique_report_budget_eur":stats["unique_report_budget_eur"],"unique_report_budget_cny":stats["unique_report_budget_cny"]},ensure_ascii=False))
