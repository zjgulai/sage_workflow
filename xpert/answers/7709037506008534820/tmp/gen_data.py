#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037506008534820 售假商家强制清退方案。"""
import json, math, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037506008534820"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLATFORM = "棉朵BloomBaby严选开放平台"
FREEZE, ENTRY = date(2026, 11, 20), date(2022, 4, 18)
MERCHANT_ID, SHOP_NAME = "M-BB-2609", "棉朵BloomBaby母婴专营店"
BASE_DEPOSIT = Decimal("100000.00")
ANNUAL_COEF_RATE = Decimal("0.02")
MAX_COEF_YEARS = 5
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL): os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dec6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6_text(ratio): return f"{dec6(D(ratio)*100):.6f}%"
def dt(s): return date.fromisoformat(s)

# ---------- source data ----------
# evidence_id, date, dimension, quantity, status, evidence summary
EVIDENCE_DETAIL_ROWS = [
 ("EV-01","2026-10-28","confirmed_test",1,"已锁定","平台神秘抽检确认BB-BT260批次B2709为售假商品"),
 ("EV-02","2026-11-02","confirmed_test",1,"已锁定","独立复检机构复核同一批次仍为售假商品"),
 ("EV-03","2026-02-14","repeat_warning",1,"已锁定","12个月内存在一次售假警告并完成签收"),
 ("EV-04","2026-11-05","complaint_cluster",9,"已锁定","30天内有效售假投诉聚类9件"),
 ("EV-05","2026-11-06","missing_traceability",3,"已锁定","3个采购批次无法提供完整溯源凭证"),
 ("EV-06","2026-11-07","missing_traceability",1,"已锁定","另1个补仓批次授权链路断裂"),
 ("EV-07","2026-11-08","obstruction",1,"已锁定","商家未按时提交整改说明并拒绝配合召回"),
 ("EV-08","2026-11-09","chain_support",0,"已锁定","交易、物流、客服与检测证据链已交叉核验")]
# key, display, unit point, direct trigger, note
EVIDENCE_RULE_ROWS = [
 ("confirmed_test","确认售假检测",25,"是","独立检测或复检确认，1件即触发强制清退核验"),
 ("repeat_warning","12个月内重复售假警告",15,"否","重复售假加重级别并穿透普通整改通道"),
 ("complaint_cluster","30日有效投诉聚类",1,"否","按有效投诉件数计分"),
 ("missing_traceability","缺失溯源批次",2,"否","按无法闭环的采购批次计分"),
 ("obstruction","拒不配合处置",10,"否","拒绝召回、拒交材料或拖延执行计入")]
EVIDENCE_DETAIL = [dict(id=a,date=dt(b),dimension=c,qty=d,status=e,summary=f) for a,b,c,d,e,f in EVIDENCE_DETAIL_ROWS]
QTY = {key:sum(x["qty"] for x in EVIDENCE_DETAIL if x["dimension"]==key) for key,_,_,_,_ in EVIDENCE_RULE_ROWS}
EVIDENCE_DIMS = []
for key,name,unit,direct,note in EVIDENCE_RULE_ROWS:
    qty=QTY[key]; unit_d=D(unit); points=D(qty)*unit_d
    EVIDENCE_DIMS.append(dict(key=key,name=name,qty=qty,unit=unit_d,points=points,direct=direct,note=note))
EVIDENCE_SCORE = sum((x["points"] for x in EVIDENCE_DIMS),D(0))
CONFIRMED_TEST_QTY = QTY["confirmed_test"]; REPEAT_QTY = QTY["repeat_warning"]
TRIGGER_TEXT = "触发强制清退核验" if CONFIRMED_TEST_QTY>=1 and EVIDENCE_SCORE>=50 else "不触发"
LEVEL = "三级严重售假·强制清退" if CONFIRMED_TEST_QTY>=1 and (EVIDENCE_SCORE>=80 or REPEAT_QTY>=1) else "二级售假·强制清退" if CONFIRMED_TEST_QTY>=1 else "一级售假·限期整改"
FORFEIT_RATE = D("1") if LEVEL.startswith("三级") else D("0.60") if LEVEL.startswith("二级") else D("0.30")
LEVEL_SETTLEMENT_COEF = D("0.40") if LEVEL.startswith("三级") else D("0.60") if LEVEL.startswith("二级") else D("0.80")
assert (QTY["confirmed_test"],QTY["repeat_warning"],QTY["complaint_cluster"],QTY["missing_traceability"],QTY["obstruction"]) == (2,1,9,4,1)
assert EVIDENCE_SCORE == D(92) and TRIGGER_TEXT == "触发强制清退核验" and LEVEL == "三级严重售假·强制清退"

# deposit ledger: date, type, direction, amount, signed amount, note
DEPOSIT_ROWS = [
 ("2022-04-18","入驻缴纳","存入",D("100000.00"),D("100000.00"),"开店基础保证金"),
 ("2024-04-20","年限补缴","存入",D("4000.00"),D("4000.00"),"满2滚动年系数补缴"),
 ("2025-04-20","年限补缴","存入",D("2000.00"),D("2000.00"),"满3滚动年系数补缴"),
 ("2026-03-02","前次违约扣款","扣减",D("6000.00"),D("-6000.00"),"售假警告违约扣款"),
 ("2026-03-18","扣款后补足","存入",D("6000.00"),D("6000.00"),"按平台通知补足保证金"),
 ("2026-04-20","年限补缴","存入",D("2000.00"),D("2000.00"),"满4滚动年系数补缴")]
DEPOSIT_LEDGER = [dict(date=dt(a),type=b,direction=c,amount=money(d),signed=money(e),note=f) for a,b,c,d,e,f in DEPOSIT_ROWS]
TENURE_DAYS = (FREEZE-ENTRY).days
FULL_YEARS = TENURE_DAYS//365
TENURE_COEF = D(min(FULL_YEARS,MAX_COEF_YEARS))*ANNUAL_COEF_RATE
REQUIRED_DEPOSIT = money(BASE_DEPOSIT*(D(1)+TENURE_COEF))
LEDGER_BALANCE = sum((x["signed"] for x in DEPOSIT_LEDGER),D(0))
DEPOSIT_DIFF = money(LEDGER_BALANCE-REQUIRED_DEPOSIT)
DEPOSIT_FORFEIT = money(LEDGER_BALANCE*FORFEIT_RATE)
DEPOSIT_REFUNDABLE = money(LEDGER_BALANCE-DEPOSIT_FORFEIT)
assert TENURE_DAYS == 1677 and FULL_YEARS == 4 and TENURE_COEF == D("0.08")
assert REQUIRED_DEPOSIT == D("108000.00") and LEDGER_BALANCE == D("108000.00") and DEPOSIT_DIFF == D("0.00")

# order_id, order date, sku, batch, category, payment, refund due, counterfeit status
ORDER_ROWS = [
 ("SO-01","2026-11-01","BB-BT240","B2708","A",D("6800.40"),D("0.00"),"无售假"),
 ("SO-02","2026-11-02","BB-BT240S","B2708","A",D("4200.75"),D("0.00"),"无售假"),
 ("SO-03","2026-11-03","BB-BC010","B2706","A",D("3900.20"),D("0.00"),"无售假"),
 ("SO-04","2026-11-03","BB-BT260","B2709","A",D("5200.60"),D("5200.60"),"确认售假"),
 ("SO-05","2026-11-04","BB-BT300","B2707","A",D("3600.35"),D("0.00"),"无售假"),
 ("SO-06","2026-11-05","BB-BT320","B2707","A",D("4700.90"),D("0.00"),"无售假"),
 ("SO-07","2026-11-06","BB-BT240","B2708","A",D("3100.50"),D("0.00"),"无售假"),
 ("SO-08","2026-11-07","BB-BT320","B2707","A",D("5800.25"),D("0.00"),"无售假"),
 ("SO-09","2026-11-08","BB-BT240","B2708","B",D("4300.45"),D("0.00"),"无售假"),
 ("SO-10","2026-11-09","BB-BT240S","B2708","B",D("2800.65"),D("0.00"),"无售假"),
 ("SO-11","2026-11-09","BB-BT260","B2709","B",D("5100.30"),D("5100.30"),"疑似售假"),
 ("SO-12","2026-11-10","BB-BC010","B2706","B",D("3600.80"),D("0.00"),"无售假"),
 ("SO-13","2026-11-10","BB-BT300","B2707","B",D("6200.10"),D("0.00"),"无售假"),
 ("SO-14","2026-11-11","BB-BT240","B2708","D",D("4600.40"),D("1200.00"),"无售假"),
 ("SO-15","2026-11-11","BB-BT260","B2709","D",D("3900.55"),D("3900.55"),"疑似售假"),
 ("SO-16","2026-11-12","BB-BT300","B2707","D",D("5400.75"),D("1800.00"),"无售假"),
 ("SO-17","2026-11-12","BB-BT320","B2707","D",D("3300.25"),D("900.00"),"无售假"),
 ("SO-18","2026-11-13","BB-BT240","B2708","E",D("4100.30"),D("4100.30"),"无售假"),
 ("SO-19","2026-11-13","BB-BT260","B2709","E",D("4700.85"),D("4700.85"),"疑似售假"),
 ("SO-20","2026-11-14","BB-BC010","B2706","E",D("3500.45"),D("3500.45"),"无售假"),
 ("SO-21","2026-11-15","BB-BT260","B2709","U",D("5600.60"),D("5600.60"),"确认售假"),
 ("SO-22","2026-11-15","BB-BT260","B2709","U",D("4800.75"),D("4800.75"),"确认售假"),
 ("SO-23","2026-11-16","BB-BT260","B2709","U",D("5200.20"),D("5200.20"),"确认售假"),
 ("SO-24","2026-11-16","BB-BT260","B2709","U",D("6100.90"),D("6100.90"),"确认售假")]
BASE_COEF = {"A":D("1.00"),"B":D("0.80"),"D":D("0.50"),"E":D("0.00"),"U":D("0.00")}
CATEGORY_DESC = {"A":"已完成且无售后","B":"在途或未确认收货","D":"售后处理中","E":"退款中","U":"售假争议冻结"}
def order_action(o):
    if o["counterfeit"] == "确认售假": return "退款并3倍赔付；订单关闭且证据归档"
    if o["counterfeit"] == "疑似售假": return "继续冻结，复检确认前不得结算"
    return {"A":"纳入系数测算，清偿后复核","B":"监控在途，签收或拦截后复核","D":"售后优先结案","E":"退款结案，不得结算","U":"售假冻结，不得结算"}[o["category"]]
ORDERS=[]
for oid,od,sku,batch,cat,pay,refund,counterfeit in ORDER_ROWS:
    pay,refund=money(pay),money(refund)
    net=money(max(pay-refund,D(0)))
    base=money(net*BASE_COEF[cat])
    weighted=money(base*LEVEL_SETTLEMENT_COEF)
    comp_flag = "是" if counterfeit=="确认售假" else "否"
    comp = money(max(D("500.00"),money(pay*3))) if comp_flag=="是" else D("0.00")
    refund_priority = "P1-售假退款" if refund>0 and counterfeit=="确认售假" else "P1-普通退款" if refund>0 else "无退款"
    o=dict(id=oid,date=dt(od),sku=sku,batch=batch,category=cat,payment=pay,refund=refund,counterfeit=counterfeit,
           net=net,base_coef=BASE_COEF[cat],level_coef=LEVEL_SETTLEMENT_COEF,base=base,weighted=weighted,
           comp_flag=comp_flag,comp=comp,refund_priority=refund_priority)
    o["action"]=order_action(o)
    ORDERS.append(o)
ORDER_TOTAL=len(ORDERS)
CAT_ORDER=["A","B","D","E","U"]
CAT_CNT=Counter(o["category"] for o in ORDERS)
STATUS_CNT=Counter(o["counterfeit"] for o in ORDERS)
PAY_TOTAL=sum((o["payment"] for o in ORDERS),D(0))
REFUND_TOTAL=sum((o["refund"] for o in ORDERS),D(0))
NET_AFTER_REFUND=money(PAY_TOTAL-REFUND_TOTAL)
BASE_SETTLEMENT_TOTAL=sum((o["base"] for o in ORDERS),D(0))
WEIGHTED_SETTLEMENT=sum((o["weighted"] for o in ORDERS),D(0))
COMP_TOTAL=sum((o["comp"] for o in ORDERS),D(0))
COMP_IDS=[o["id"] for o in ORDERS if o["comp_flag"]=="是"]
REFUND_COUNT=sum(1 for o in ORDERS if o["refund"]>0)
RISK_RESERVE=money(NET_AFTER_REFUND-WEIGHTED_SETTLEMENT)
COMP_FROM_SETTLEMENT=money(min(WEIGHTED_SETTLEMENT,COMP_TOTAL))
MERCHANT_FINAL=money(max(WEIGHTED_SETTLEMENT-COMP_TOTAL,D(0)))
COMP_GAP_AFTER_SETTLEMENT=money(max(COMP_TOTAL-COMP_FROM_SETTLEMENT,D(0)))
DEPOSIT_CONSUMER_ALLOC=money(min(COMP_GAP_AFTER_SETTLEMENT,DEPOSIT_FORFEIT))
COMP_UNFUNDED=money(COMP_GAP_AFTER_SETTLEMENT-DEPOSIT_CONSUMER_ALLOC)
PLATFORM_RETAINED=money(DEPOSIT_FORFEIT-DEPOSIT_CONSUMER_ALLOC)
CONSUMER_PROTECTION_TOTAL=money(REFUND_TOTAL+COMP_TOTAL)
assert len(ORDERS)==24 and CAT_CNT=={"A":8,"B":5,"D":4,"E":3,"U":4}, CAT_CNT
assert STATUS_CNT=={"无售假":16,"疑似售假":3,"确认售假":5}, STATUS_CNT
assert COMP_IDS==["SO-04","SO-21","SO-22","SO-23","SO-24"]
assert (PAY_TOTAL,REFUND_TOTAL,NET_AFTER_REFUND)==(D("110512.25"),D("52105.50"),D("58406.75"))
assert (BASE_SETTLEMENT_TOTAL,WEIGHTED_SETTLEMENT,COMP_TOTAL)==(D("50325.66"),D("20130.26"),D("80709.15"))
assert (RISK_RESERVE,COMP_GAP_AFTER_SETTLEMENT,DEPOSIT_CONSUMER_ALLOC,PLATFORM_RETAINED)==(D("38276.49"),D("60578.89"),D("60578.89"),D("47421.11"))
assert MERCHANT_FINAL==D("0.00") and COMP_UNFUNDED==D("0.00") and CONSUMER_PROTECTION_TOTAL==D("132814.65")

NODE_ROWS=[
 ("N0",0,"清退专员","无","冻结店铺、商品、订单、保证金与待结账户","冻结回执完整","待执行"),
 ("N1",3,"合规专员","N0","送达强制清退通知与售假证据包","商家签收或公告送达完成","待执行"),
 ("N2",7,"风控运营","N1","申诉与补充证据截止，复核证据链","申诉期关闭且复核记录归档","待执行"),
 ("N3",15,"商家运营","N2","完成第一顺位消费者退款核销","退款差异为0","待执行"),
 ("N4",30,"清退专员","N3","完成消费者赔付与保证金划转","赔付未弥补缺口为0","待执行"),
 ("N5",60,"平台治理经理","N4","复核90天风险准备和售后新增赔付","风险准备台账闭合","待执行"),
 ("N6",90,"平台治理经理","N5","终期清算、归档并关闭清退案","节点闭合且审计包归档","待执行")]
NODES=[dict(id=a,offset=b,date=FREEZE+timedelta(days=b),owner=c,dep=d,action=e,exit=f,status=g) for a,b,c,d,e,f,g in NODE_ROWS]
assert (NODES[-1]["date"]-FREEZE).days==90 and NODES[-1]["date"]==date(2027,2,18)

# ---------- workbook helpers ----------
HDR=PatternFill("solid",fgColor="1F4E78"); HF=Font(color="FFFFFF",bold=True,size=10)
TF=Font(bold=True,size=12,color="1F4E78"); NF=Font(italic=True,size=9,color="595959")
CACHE={}; EXPECT={}; NUM2='0.00'; PCT6='0.000000%'; INT='#,##0'; COEF6='0.000000'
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
def criteria_match(value,criteria):
    if isinstance(criteria,str):
        for op in (">=","<=","<>",">","<"):
            if criteria.startswith(op):
                raw=criteria[len(op):]
                try: bound=float(raw)
                except ValueError: return value != raw if op=="<>" else value==criteria
                try: vv=float(value)
                except (TypeError,ValueError): return False
                return {">=":vv>=bound,"<=":vv<=bound,">":vv>bound,"<":vv<bound,"<>":vv!=bound}[op]
    return value==criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if criteria_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i]==criterion if not isinstance(criterion,str) else criteria_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if criteria_match(value,criteria)),0)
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,'INT':lambda x: math.floor(float(x)),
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
sheet_table(wb,"清退任务书",f"{PLATFORM} · 售假强制清退任务书",["项目","内容"],[
 ["平台主体",f"{COMPANY}（平台：{PLATFORM}）"],["清退对象",f"{MERCHANT_ID}｜{SHOP_NAME}"],["冻结时点","2026-11-20 09:00"],["清退性质","确认售假三级严重违规；强制清退，非商家主动退出"],
 ["核心任务","保证金罚没、结算系数测算、消费者赔付优先、90天节点编排"],["交付物","售假商家强制清退方案.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,110])
sheet_table(wb,"处置规则",f"{PLATFORM} · 清退规则QR-01~09",["规则","项目","执行口径"],[
 ["QR-01","触发条件","确认售假检测数量≥1且证据链完整，即触发强制清退核验"],["QR-02","违规积分","积分=Σ(证据数量×单位分)；单位分见计分维度"],["QR-03","级别判定","确认售假且积分≥80或12个月内重复售假，判三级严重售假强制清退"],
 ["QR-04","保证金方向","三级严重售假罚没比例100%；罚没不是退还，商家可退金额为0"],["QR-05","年限系数","完整滚动年数=INT((冻结日-入驻日)/365)，每年2%，最多5年"],["QR-06","结算系数","状态基础系数A/B/D/E/U=1.00/0.80/0.50/0/0；三级清退系数0.40"],
 ["QR-07","消费者优先","退款第一顺位，确认售假赔付第二顺位；均先于平台罚没留存和商家结算"],["QR-08","赔付公式","确认售假订单赔付额=MAX(500,ROUND(支付金额×3,2))"],["QR-09","90天节点","T+0/3/7/15/30/60/90编排，T+90终期清算"]],[12,18,108])
sheet_table(wb,"系数与顺位",f"{PLATFORM} · 系数与资金优先顺位",["项目","取值","说明"],[
 ["A状态基础系数",1.00,"已完成且无售后"],["B状态基础系数",0.80,"在途或未确认收货"],["D状态基础系数",0.50,"售后处理中"],["E状态基础系数",0.00,"退款中"],["U状态基础系数",0.00,"售假争议冻结"],
 ["三级清退系数",0.40,"乘以订单基准净额形成清退加权待结"],["第一顺位","消费者退款","从待结支付总额中先扣除"],["第二顺位","消费者赔付","先动用清退加权待结，再动用罚没保证金"],["第三顺位","平台罚没留存","罚没保证金扣除消费者划转后的留存"],["第四顺位","商家结算","本方案计算结果为0"]],[24,16,76],{2:"0.000000"})
wb.save(os.path.join(ATT,"附件01_清退任务书与处置规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"证据明细",f"{PLATFORM} · 售假证据明细",["证据ID","日期","计分维度","数量","状态","证据摘要"],
 [[e["id"],e["date"],e["dimension"],e["qty"],e["status"],e["summary"]] for e in EVIDENCE_DETAIL],
 [12,14,24,10,12,86],{2:"yyyy-mm-dd",4:INT})
sheet_table(wb,"计分维度",f"{PLATFORM} · 违规积分维度",["维度","名称","数量","单位分","加权分","直接触发","说明"],
 [[x["key"],x["name"],x["qty"],float(x["unit"]),float(x["points"]),x["direct"],x["note"]] for x in EVIDENCE_DIMS],
 [24,28,10,12,12,12,72],{3:INT,4:NUM2,5:NUM2},
 ["违规积分=50+15+9+8+10=92；确认售假且积分≥80，判三级严重售假强制清退。"])
sheet_table(wb,"级别规则",f"{PLATFORM} · 清退级别规则",["级别","判定条件","保证金罚没比例","清退结算系数"],[
 ["一级售假·限期整改","确认售假但积分<50且无重复违规",0.30,0.80],["二级售假·强制清退","确认售假但未达三级条件",0.60,0.60],["三级严重售假·强制清退","确认售假且积分≥80或12个月内重复售假",1.00,0.40]],
 [28,72,18,18],{3:PCT6,4:COEF6})
wb.save(os.path.join(ATT,"附件02_售假证据与级别核验.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商家主档",f"{PLATFORM} · 商家主档",["字段","值"],[
 ["商家ID",MERCHANT_ID],["店铺名称",SHOP_NAME],["经营主体",COMPANY],["主营类目","母婴喂养用品"],["入驻日",ENTRY],["冻结日",FREEZE],["清退性质","售假强制清退"]],[24,90],{5:"yyyy-mm-dd",6:"yyyy-mm-dd"})
sheet_table(wb,"保证金流水",f"{PLATFORM} · 保证金台账流水",["日期","类型","方向","金额","签名金额","说明"],
 [[x["date"],x["type"],x["direction"],float(x["amount"]),float(x["signed"]),x["note"]] for x in DEPOSIT_LEDGER],
 [14,20,12,16,16,70],{1:"yyyy-mm-dd",4:NUM2,5:NUM2},
 ["签名金额合计108,000.00元；前次违约扣款已补足，不改变当前可用余额。"])
sheet_table(wb,"年限系数口径",f"{PLATFORM} · 保证金年限系数",["项目","口径"],[
 ["完整滚动年数","INT((冻结日-入驻日)/365)=4"],["年限系数","完整滚动年数×2%，最多5年，本题8.000000%"],["应缴保证金","100,000.00×(1+8%)=108,000.00"],["强制清退方向","三级严重售假罚没100%，不向商家退还"],["与协商退出区隔","主动退出题按年限系数计算退还；本题按罚没与消费者赔付顺位处置"]],[26,100])
wb.save(os.path.join(ATT,"附件03_保证金与结算台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"未结订单清单",f"{PLATFORM} · 24笔未结订单与消费者赔付输入",["订单ID","订单日期","SKU","批次","订单状态","支付金额","应退消费者金额","售假状态"],
 [[o["id"],o["date"],o["sku"],o["batch"],o["category"],float(o["payment"]),float(o["refund"]),o["counterfeit"]] for o in ORDERS],
 [12,14,14,12,12,14,16,14],{2:"yyyy-mm-dd",6:NUM2,7:NUM2})
sheet_table(wb,"分类口径",f"{PLATFORM} · 订单分类与赔付口径",["分类/状态","含义","基础系数/口径"],[
 ["A","已完成且无售后",1.00],["B","在途或未确认收货",0.80],["D","售后处理中",0.50],["E","退款中",0.00],["U","售假争议冻结",0.00],
 ["确认售假","赔付标记=是","赔付额=MAX(500,ROUND(支付金额×3,2))"],["疑似售假","复检前冻结","不产生确认售假赔付"],["无售假","正常清算输入","仍按订单状态基础系数折算"]],[20,54,46],{3:COEF6},
 ["订单状态分类计数A/B/D/E/U=8/5/4/3/4；确认售假订单为SO-04、SO-21、SO-22、SO-23、SO-24。"])
wb.save(os.path.join(ATT,"附件04_未结订单与消费者赔付清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"90天节点",f"{PLATFORM} · 强制清退90天节点编排",["节点","偏移天数","责任角色","前置节点","关键动作","退出标准","状态"],
 [[n["id"],n["offset"],n["owner"],n["dep"],n["action"],n["exit"],n["status"]] for n in NODES],
 [10,12,18,12,64,42,12],{2:INT},
 ["计划日期=冻结日+偏移天数；T+90为2027-02-18。"])
sheet_table(wb,"统计口径",f"{PLATFORM} · 统计与勾稽口径",["项目","口径","闭合要求"],[
 ["订单计数","A/B/D/E/U互斥分类","分类合计=24"],["售假状态","确认售假/疑似售假/无售假","状态合计=24"],["待结支付总额","24笔支付金额求和","分类金额合计=总额"],["消费者退款","应退消费者金额逐笔求和","第一顺位"],
 ["清退加权待结","ROUND(订单基准净额×0.40,2)逐笔求和","明细=汇总"],["消费者赔付","确认售假订单逐笔计算","资金来源闭合"],["保证金罚没","台账余额×100%","消费者划转+平台留存=罚没额"],["90天节点","T+90-T+0","跨度=90天"],["百分比","数量/24或金额/罚没额","0.000000%格式"]],[24,66,54])
sheet_table(wb,"区隔说明",f"{PLATFORM} · 强制清退与协商退出区隔",["维度","本题记径","姊妹题记径"],[
 ["清退性质","售假触发，平台强制清退","商家主动退出，协商清退"],["保证金方向","100%罚没，不向商家退还","按年限系数计算退还"],["资金优先","消费者退款与赔付优先于平台罚没留存","无售假赔付罚没，重点核对退还"],["节点结构","T+0/3/7/15/30/60/90强制节点","资料归档与退出确认节点"],["禁区","不得套用协商退还公式","不得套用售假罚没公式"]],[22,60,60])
wb.save(os.path.join(ATT,"附件05_90天节点与统计口径.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="清退方案总览"
ws.cell(1,1,f"{PLATFORM} · 售假商家强制清退方案").font=TF; ws.merge_cells("A1:F1")
baseinfo=[(3,"冻结日",FREEZE,"yyyy-mm-dd"),(4,"入驻日",ENTRY,"yyyy-mm-dd"),(5,"在营天数",("=B3-B4",TENURE_DAYS),INT),(6,"完整滚动年数",("=INT(B5/365)",FULL_YEARS),INT),(7,"保证金年限系数",("=MIN(B6,5)*0.02",float(TENURE_COEF)),PCT6),(8,"清退结算系数",("='触发与级别核验'!B16",float(LEVEL_SETTLEMENT_COEF)),COEF6),(9,"T+90截止日期",("=B3+90",to_excel(FREEZE+timedelta(days=90))),"yyyy-mm-dd")]
for row,label,val,fmt in baseinfo:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结论","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ("清退结论",("='触发与级别核验'!B14",LEVEL),"确认售假、积分92、重复售假"),
 ("违规积分",("='触发与级别核验'!B10",float(EVIDENCE_SCORE)),"五类证据加权"),
 ("待结订单数",("=COUNTA('待结订单与结算系数'!A4:A27)",ORDER_TOTAL),"24笔逐笔核验"),
 ("待结支付总额",("='待结订单与结算系数'!F28",float(PAY_TOTAL)),"消费者支付金额"),
 ("消费者退款优先额",("='消费者赔付优先顺位'!B4",float(REFUND_TOTAL)),"第一顺位"),
 ("确认售假赔付额",("='消费者赔付优先顺位'!B8",float(COMP_TOTAL)),"第二顺位"),
 ("清退加权待结",("='消费者赔付优先顺位'!B6",float(WEIGHTED_SETTLEMENT)),"状态系数×三级系数"),
 ("保证金罚没额",("='保证金处置测算'!B13",float(DEPOSIT_FORFEIT)),"100%罚没"),
 ("保证金划转消费者赔付",("='保证金处置测算'!B15",float(DEPOSIT_CONSUMER_ALLOC)),"第二顺位资金补足"),
 ("平台罚没留存",("='保证金处置测算'!B17",float(PLATFORM_RETAINED)),"第三顺位"),
 ("商家最终可结",("='消费者赔付优先顺位'!B15",float(MERCHANT_FINAL)),"第四顺位，本方案为0"),
 ("T+90终期节点",("='90天节点编排'!C10",to_excel(NODES[-1]["date"])),"2027-02-18终期清算")]
for i,(name,val,note) in enumerate(overview,12):
    put(ws,i,1,name); put(ws,i,2,val,fmt=(NUM2 if i in range(15,23) else "yyyy-mm-dd" if i==23 else INT if i in (13,14) else None)); put(ws,i,3,note)
autowidth(ws,[28,28,62]); wrap_all(ws,1)

ws=wb.create_sheet("触发与级别核验")
eh=["维度ID","证据维度","数量","单位分","加权分","直接触发","复核状态","说明"]
ws.cell(1,1,f"{PLATFORM} · 清退触发条件与级别判定").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,x in enumerate(EVIDENCE_DIMS,4):
    vals=[x["key"],x["name"],x["qty"],float(x["unit"]),(f"=C{row}*D{row}",float(x["points"])),x["direct"],"已锁定",x["note"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==3 else NUM2 if j in (4,5) else None)
for row,label,formula,val,fmt in [
 (10,"违规积分","=SUM(E4:E8)",float(EVIDENCE_SCORE),NUM2),(11,"确认售假检测数量","=C4",CONFIRMED_TEST_QTY,INT),(12,"12个月内重复售假警告","=C5",REPEAT_QTY,INT),
 (13,"触发结论",'=IF(AND(B11>=1,B10>=50),"触发强制清退核验","不触发")',TRIGGER_TEXT,None),
 (14,"清退级别",'=IF(AND(B11>=1,OR(B10>=80,B12>=1)),"三级严重售假·强制清退",IF(B11>=1,"二级售假·强制清退","一级售假·限期整改"))',LEVEL,None),
 (15,"保证金罚没比例",'=IF(B14="三级严重售假·强制清退",1,IF(B14="二级售假·强制清退",0.6,0.3))',float(FORFEIT_RATE),PCT6),
 (16,"清退结算系数",'=IF(B14="三级严重售假·强制清退",0.4,IF(B14="二级售假·强制清退",0.6,0.8))',float(LEVEL_SETTLEMENT_COEF),COEF6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,(formula,val),fmt=fmt)
put(ws,18,1,"判级说明",bold=True); put(ws,18,2,"确认售假检测2件、违规积分92、12个月内重复售假1次，满足三级严重售假强制清退。")
for j,h in enumerate(["证据ID","日期","维度","数量","状态","摘要"],1): put(ws,21,j,h,bold=True,fill=HDR)
for row,e in enumerate(EVIDENCE_DETAIL,22):
    vals=[e["id"],e["date"],e["dimension"],e["qty"],e["status"],e["summary"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==2 else INT if j==4 else None)
autowidth(ws,[22,28,10,12,12,12,14,88]); wrap_all(ws,1); ws.freeze_panes="A4"

ws=wb.create_sheet("保证金处置测算")
ws.cell(1,1,f"{PLATFORM} · 保证金年限系数与罚没测算").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"入驻日",ENTRY,"yyyy-mm-dd"),(4,"冻结日",("='清退方案总览'!B3",to_excel(FREEZE)),"yyyy-mm-dd"),(5,"在营天数",("=B4-B3",TENURE_DAYS),INT),(6,"完整滚动年数",("=INT(B5/365)",FULL_YEARS),INT),
 (7,"保证金年限系数",("=MIN(B6,5)*0.02",float(TENURE_COEF)),PCT6),(8,"基础保证金",float(BASE_DEPOSIT),NUM2),(9,"应缴保证金",("=ROUND(B8*(1+B7),2)",float(REQUIRED_DEPOSIT)),NUM2),
 (10,"台账余额",("=SUM(E23:E28)",float(LEDGER_BALANCE)),NUM2),(11,"应缴差异",("=ROUND(B10-B9,2)",float(DEPOSIT_DIFF)),NUM2),(12,"罚没比例",("='触发与级别核验'!B15",float(FORFEIT_RATE)),PCT6),
 (13,"保证金罚没额",("=ROUND(B10*B12,2)",float(DEPOSIT_FORFEIT)),NUM2),(14,"保证金可退金额",("=ROUND(B10-B13,2)",float(DEPOSIT_REFUNDABLE)),NUM2),
 (15,"消费者赔付划转",("='消费者赔付优先顺位'!B12",float(DEPOSIT_CONSUMER_ALLOC)),NUM2),(16,"未弥补消费者赔付",("='消费者赔付优先顺位'!B13",float(COMP_UNFUNDED)),NUM2),
 (17,"平台罚没留存",("=ROUND(B13-B15,2)",float(PLATFORM_RETAINED)),NUM2),(18,"消费者划转占罚没比",("=IF(B13=0,0,B15/B13)",float(DEPOSIT_CONSUMER_ALLOC/DEPOSIT_FORFEIT)),PCT6),
 (19,"保证金退还方向",('=IF(B14=0,"不向商家退还","按差额退还")',"不向商家退还"),None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,21,1,"保证金台账流水",bold=True)
for j,h in enumerate(["日期","类型","方向","金额","签名金额","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
for row,x in enumerate(DEPOSIT_LEDGER,23):
    vals=[x["date"],x["type"],x["direction"],float(x["amount"]),float(x["signed"]),x["note"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==1 else NUM2 if j in (4,5) else None)
put(ws,30,1,"方向说明",bold=True); put(ws,30,2,"本题为售假强制清退：保证金100%罚没，不向商家退还；罚没金额先补足消费者赔付，余额由平台留存。")
autowidth(ws,[24,24,16,16,16,80]); wrap_all(ws,1)

ws=wb.create_sheet("待结订单与结算系数")
oh=["订单ID","订单日期","SKU","批次","订单状态","支付金额","应退消费者金额","扣除退款后金额","状态基础系数","级别结算系数","订单基准净额","清退加权待结","售假状态","赔付标记","消费者赔付额","退款优先级","执行动作"]
ws.cell(1,1,f"{PLATFORM} · 24笔未结订单逐笔测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(oh))
for j,h in enumerate(oh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,o in enumerate(ORDERS,4):
    static=[o["id"],o["date"],o["sku"],o["batch"],o["category"],float(o["payment"]),float(o["refund"])]
    for j,v in enumerate(static,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==2 else NUM2 if j in (6,7) else None)
    forms=[
     (8,f"=MAX(F{row}-G{row},0)",float(o["net"]),NUM2),
     (9,f'=IF(E{row}="A",1,IF(E{row}="B",0.8,IF(E{row}="D",0.5,0)))',float(o["base_coef"]),COEF6),
     (10,"='触发与级别核验'!$B$16",float(o["level_coef"]),COEF6),
     (11,f"=ROUND(H{row}*I{row},2)",float(o["base"]),NUM2),
     (12,f"=ROUND(K{row}*J{row},2)",float(o["weighted"]),NUM2),
     (13,o["counterfeit"],None,None),
     (14,f'=IF(M{row}="确认售假","是","否")',o["comp_flag"],None),
     (15,f'=IF(N{row}="是",MAX(500,ROUND(F{row}*3,2)),0)',float(o["comp"]),NUM2),
     (16,f'=IF(G{row}>0,IF(M{row}="确认售假","P1-售假退款","P1-普通退款"),"无退款")',o["refund_priority"],None),
     (17,f'=IF(M{row}="确认售假","退款并3倍赔付；订单关闭且证据归档",IF(M{row}="疑似售假","继续冻结，复检确认前不得结算",IF(E{row}="A","纳入系数测算，清偿后复核",IF(E{row}="B","监控在途，签收或拦截后复核",IF(E{row}="D","售后优先结案","退款结案，不得结算")))))',o["action"],None)]
    for col,f,v,fmt in forms:
        put(ws,row,col,(f,v) if isinstance(f,str) and f.startswith("=") else f,fmt=fmt)
put(ws,28,1,"合计",bold=True)
for col,val in [(6,float(PAY_TOTAL)),(7,float(REFUND_TOTAL)),(8,float(NET_AFTER_REFUND)),(11,float(BASE_SETTLEMENT_TOTAL)),(12,float(WEIGHTED_SETTLEMENT)),(15,float(COMP_TOTAL))]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=NUM2,bold=True)
put(ws,30,1,"状态分类汇总",bold=True)
sh=["状态","说明","订单数","支付金额","退款金额","退款后净额","订单基准净额","清退加权待结","消费者赔付额"]
for j,h in enumerate(sh,1): put(ws,31,j,h,bold=True,fill=HDR)
for row,cat in enumerate(CAT_ORDER,32):
    vals=[cat,CATEGORY_DESC[cat],
     (f'=COUNTIF($E$4:$E$27,A{row})',CAT_CNT[cat]),
     (f'=SUMIF($E$4:$E$27,A{row},$F$4:$F$27)',float(sum((o["payment"] for o in ORDERS if o["category"]==cat),D(0)))),
     (f'=SUMIF($E$4:$E$27,A{row},$G$4:$G$27)',float(sum((o["refund"] for o in ORDERS if o["category"]==cat),D(0)))),
     (f'=SUMIF($E$4:$E$27,A{row},$H$4:$H$27)',float(sum((o["net"] for o in ORDERS if o["category"]==cat),D(0)))),
     (f'=SUMIF($E$4:$E$27,A{row},$K$4:$K$27)',float(sum((o["base"] for o in ORDERS if o["category"]==cat),D(0)))),
     (f'=SUMIF($E$4:$E$27,A{row},$L$4:$L$27)',float(sum((o["weighted"] for o in ORDERS if o["category"]==cat),D(0)))),
     (f'=SUMIF($E$4:$E$27,A{row},$O$4:$O$27)',float(sum((o["comp"] for o in ORDERS if o["category"]==cat),D(0))))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==3 else NUM2 if j>=4 else None)
put(ws,37,1,"合计",bold=True)
for col,val in [(3,ORDER_TOTAL),(4,float(PAY_TOTAL)),(5,float(REFUND_TOTAL)),(6,float(NET_AFTER_REFUND)),(7,float(BASE_SETTLEMENT_TOTAL)),(8,float(WEIGHTED_SETTLEMENT)),(9,float(COMP_TOTAL))]:
    L=get_column_letter(col); put(ws,37,col,(f"=SUM({L}32:{L}36)",val),fmt=INT if col==3 else NUM2,bold=True)
for j,h in enumerate(["售假状态","订单数","占比"],1): put(ws,39,j,h,bold=True,fill=HDR)
for row,status in enumerate(["确认售假","疑似售假","无售假"],40):
    cnt=STATUS_CNT[status]
    put(ws,row,1,status); put(ws,row,2,(f'=COUNTIF($M$4:$M$27,A{row})',cnt),fmt=INT); put(ws,row,3,(f"=B{row}/24",cnt/24),fmt=PCT6)
put(ws,43,1,"合计",bold=True); put(ws,43,2,("=SUM(B40:B42)",ORDER_TOTAL),fmt=INT,bold=True); put(ws,43,3,("=SUM(C40:C42)",1.0),fmt=PCT6,bold=True)
put(ws,45,1,"退款订单数",bold=True); put(ws,45,2,('=COUNTIF(G4:G27,">0")',REFUND_COUNT),fmt=INT)
put(ws,46,1,"退款订单占比",bold=True); put(ws,46,2,("=B45/24",REFUND_COUNT/24),fmt=PCT6)
autowidth(ws,[12,14,14,12,12,14,16,16,14,14,16,16,14,12,16,18,52]); wrap_all(ws,1); ws.freeze_panes="A4"

ws=wb.create_sheet("消费者赔付优先顺位")
ws.cell(1,1,f"{PLATFORM} · 消费者赔付优先顺位与资金 waterfall").font=TF; ws.merge_cells("A1:D1")
waterfall=[
 (3,"待结支付总额","='待结订单与结算系数'!F28",float(PAY_TOTAL),"24笔订单支付金额"),
 (4,"第一顺位：消费者退款","='待结订单与结算系数'!G28",float(REFUND_TOTAL),"退款先于任何商家结算"),
 (5,"退款后冻结净额","=ROUND(B3-B4,2)",float(NET_AFTER_REFUND),"支付总额-消费者退款"),
 (6,"清退加权待结","='待结订单与结算系数'!L28",float(WEIGHTED_SETTLEMENT),"逐笔ROUND后求和"),
 (7,"90天冻结风险准备","=ROUND(B5-B6,2)",float(RISK_RESERVE),"未折算部分留存至T+90复核"),
 (8,"第二顺位：消费者赔付","='待结订单与结算系数'!O28",float(COMP_TOTAL),"确认售假5笔"),
 (9,"加权待结划转赔付","=MIN(B6,B8)",float(COMP_FROM_SETTLEMENT),"消费者赔付先动用可结款项"),
 (10,"赔付后商家可结","=MAX(B6-B8,0)",float(MERCHANT_FINAL),"商家结算劣后"),
 (11,"消费者赔付缺口","=MAX(B8-B9,0)",float(COMP_GAP_AFTER_SETTLEMENT),"进入罚没保证金"),
 (12,"罚没保证金划转赔付","=MIN(B11,'保证金处置测算'!B13)",float(DEPOSIT_CONSUMER_ALLOC),"罚没金额优先补消费者"),
 (13,"未弥补消费者赔付","=ROUND(B11-B12,2)",float(COMP_UNFUNDED),"必须为0"),
 (14,"第三顺位：平台罚没留存","='保证金处置测算'!B17",float(PLATFORM_RETAINED),"消费者之后才是平台留存"),
 (15,"商家最终结算支付","=B10",float(MERCHANT_FINAL),"第四顺位，本方案为0"),
 (16,"消费者当前保护总额","=ROUND(B4+B8,2)",float(CONSUMER_PROTECTION_TOTAL),"退款+确认售假赔付"),
 (17,"消费者赔付资金闭合差","=ROUND(B8-B9-B12-B13,2)",0.0,"赔付=加权待结+保证金划转+未弥补"),
 (18,"冻结净额闭合差","=ROUND(B5-B6-B7,2)",0.0,"退款后冻结净额=加权待结+风险准备")]
for row,label,formula,val,note in waterfall:
    put(ws,row,1,label,bold=True); put(ws,row,2,(formula,val),fmt=NUM2); put(ws,row,3,note)
put(ws,20,1,"顺位表",bold=True)
for j,h in enumerate(["顺位","去向","金额","资金来源/控制"],1): put(ws,21,j,h,bold=True,fill=HDR)
priority_rows=[
 (1,"消费者退款",("=B4",float(REFUND_TOTAL)),"待结支付总额先扣除"),
 (2,"消费者赔付",("=B8",float(COMP_TOTAL)),"清退加权待结+罚没保证金"),
 (3,"平台罚没留存",("=B14",float(PLATFORM_RETAINED)),"罚没保证金扣除消费者划转后"),
 (4,"商家结算",("=B15",float(MERCHANT_FINAL)),"消费者与平台顺位之后"),
 (5,"90天风险准备",("=B7",float(RISK_RESERVE)),"冻结至T+90，不支付给商家")]
for row,(rank,name,val,note) in enumerate(priority_rows,22):
    put(ws,row,1,rank,fmt=INT); put(ws,row,2,name); put(ws,row,3,val,fmt=NUM2); put(ws,row,4,note)
autowidth(ws,[30,22,66,56]); wrap_all(ws,1)

ws=wb.create_sheet("90天节点编排")
nh=["节点","偏移天数","计划日期","责任角色","前置节点","关键动作","退出标准","状态"]
ws.cell(1,1,f"{PLATFORM} · 强制清退90天节点编排").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(nh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,n in enumerate(NODES,4):
    vals=[n["id"],n["offset"],(f"='清退方案总览'!$B$3+B{row}",to_excel(n["date"])),n["owner"],n["dep"],n["action"],n["exit"],n["status"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==2 else "yyyy-mm-dd" if j==3 else None)
node_metrics=[
 (12,"节点数","=COUNTA(A4:A10)",len(NODES),INT),(13,"T+90跨度","=MAX(C4:C10)-MIN(C4:C10)",90,INT),
 (14,"第一顺位退款截止","=C7",to_excel(FREEZE+timedelta(days=15)),"yyyy-mm-dd"),(15,"赔付与保证金划转截止","=C8",to_excel(FREEZE+timedelta(days=30)),"yyyy-mm-dd"),(16,"终期清算日期","=C10",to_excel(FREEZE+timedelta(days=90)),"yyyy-mm-dd")]
for row,label,formula,val,fmt in node_metrics:
    put(ws,row,1,label,bold=True); put(ws,row,2,(formula,val),fmt=fmt)
put(ws,18,1,"节点控制",bold=True); put(ws,18,2,"T+3送达、T+7申诉截止、T+15退款核销、T+30赔付划转、T+60风险准备复核、T+90终期清算；任一前置节点未闭合不得跳节点。")
autowidth(ws,[10,12,14,18,12,70,46,12]); wrap_all(ws,1); ws.freeze_panes="A4"

ws=wb.create_sheet("统计勾稽与口径说明")
ch=["校验项","左侧值","右侧值","差异","结果","口径说明"]
ws.cell(1,1,f"{PLATFORM} · 统计汇总、计数闭合与勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("订单总数","=COUNTA('待结订单与结算系数'!A4:A27)",ORDER_TOTAL,"=24",ORDER_TOTAL,"24笔全覆盖"),
 ("分类订单合计","=SUM('待结订单与结算系数'!C32:C36)",ORDER_TOTAL,"=COUNTA('待结订单与结算系数'!A4:A27)",ORDER_TOTAL,"A/B/D/E/U互斥"),
 ("售假状态合计","=SUM('待结订单与结算系数'!B40:B42)",ORDER_TOTAL,"=24",ORDER_TOTAL,"确认/疑似/无售假互斥"),
 ("支付金额分类合计","=SUM('待结订单与结算系数'!D32:D36)",float(PAY_TOTAL),"='待结订单与结算系数'!F28",float(PAY_TOTAL),"分类金额=明细总额"),
 ("退款金额分类合计","=SUM('待结订单与结算系数'!E32:E36)",float(REFUND_TOTAL),"='待结订单与结算系数'!G28",float(REFUND_TOTAL),"第一顺位退款"),
 ("赔付金额分类合计","=SUM('待结订单与结算系数'!I32:I36)",float(COMP_TOTAL),"='待结订单与结算系数'!O28",float(COMP_TOTAL),"确认售假赔付"),
 ("确认售假订单数","=COUNTIF('待结订单与结算系数'!M4:M27,\"确认售假\")",5,"=5",5,"SO-04/SO-21/SO-22/SO-23/SO-24"),
 ("赔付标记交叉数","=COUNTIFS('待结订单与结算系数'!M4:M27,\"确认售假\",'待结订单与结算系数'!N4:N27,\"是\")",5,"=5",5,"COUNTIFS双条件"),
 ("退款订单数","=COUNTIF('待结订单与结算系数'!G4:G27,\">0\")",REFUND_COUNT,"=13",REFUND_COUNT,"应退金额>0"),
 ("保证金流水余额","=SUM('保证金处置测算'!E23:E28)",float(LEDGER_BALANCE),"='保证金处置测算'!B10",float(LEDGER_BALANCE),"流水=台账"),
 ("应缴保证金差异","='保证金处置测算'!B11",float(DEPOSIT_DIFF),"=0",0,"年限系数应缴=台账"),
 ("冻结净额闭合差","='消费者赔付优先顺位'!B18",0.0,"=0",0,"退款后净额=加权待结+风险准备"),
 ("赔付资金闭合差","='消费者赔付优先顺位'!B17",0.0,"=0",0,"赔付资金来源完整"),
 ("保证金处置闭合","='保证金处置测算'!B15+'保证金处置测算'!B17",float(DEPOSIT_FORFEIT),"='保证金处置测算'!B13",float(DEPOSIT_FORFEIT),"消费者划转+平台留存=罚没"),
 ("节点跨度","='90天节点编排'!B13",90,"=90",90,"T+90-T+0=90"),
 ("商家最终结算","='消费者赔付优先顺位'!B15",float(MERCHANT_FINAL),"=0",0,"严重售假强制清退无商家支付"),
 ("未弥补消费者赔付","='消费者赔付优先顺位'!B13",float(COMP_UNFUNDED),"=0",0,"消费者权益不得留缺口")]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
last_check_row=3+len(checks)
put(ws,last_check_row+2,1,"通过项数",bold=True); put(ws,last_check_row+2,2,(f"=COUNTIF(E4:E{last_check_row},\"通过\")",len(checks)),fmt=INT,bold=True)
# category distribution and sample stdev
start=last_check_row+5
for j,h in enumerate(["状态","订单数","订单数占比","支付金额","支付金额占比"],1): put(ws,start,j,h,bold=True,fill=HDR)
for idx,cat in enumerate(CAT_ORDER,start+1):
    cnt=CAT_CNT[cat]; amount=sum((o["payment"] for o in ORDERS if o["category"]==cat),D(0))
    put(ws,idx,1,cat); put(ws,idx,2,(f"='待结订单与结算系数'!C{31+(idx-start)}",cnt),fmt=INT)
    put(ws,idx,3,(f"=B{idx}/24",cnt/24),fmt=PCT6)
    put(ws,idx,4,(f"='待结订单与结算系数'!D{31+(idx-start)}",float(amount)),fmt=NUM2)
    put(ws,idx,5,(f"=D{idx}/'{ '待结订单与结算系数' }'!F28",float(amount/PAY_TOTAL)),fmt=PCT6)
# 上式中跨表引用不能含空格构造，改为显式公式
for idx,cat in enumerate(CAT_ORDER,start+1):
    coord=f"E{idx}"; key=(ws.title,coord)
    amount=sum((o["payment"] for o in ORDERS if o["category"]==cat),D(0))
    formula=f"=D{idx}/'待结订单与结算系数'!F28"
    ws[coord].value=formula; CACHE[key]=float(amount/PAY_TOTAL); EXPECT[key]=float(amount/PAY_TOTAL); ws[coord].number_format=PCT6
sumrow=start+6
put(ws,sumrow,1,"合计",bold=True); put(ws,sumrow,2,(f"=SUM(B{start+1}:B{start+5})",ORDER_TOTAL),fmt=INT,bold=True); put(ws,sumrow,3,(f"=SUM(C{start+1}:C{start+5})",1.0),fmt=PCT6,bold=True); put(ws,sumrow,4,(f"=SUM(D{start+1}:D{start+5})",float(PAY_TOTAL)),fmt=NUM2,bold=True); put(ws,sumrow,5,(f"=SUM(E{start+1}:E{start+5})",1.0),fmt=PCT6,bold=True)
COUNT_SHARES=[D(CAT_CNT[c])/D(ORDER_TOTAL) for c in CAT_ORDER]
mean=sum(COUNT_SHARES,D(0))/D(len(COUNT_SHARES)); count_stdev=(sum(((x-mean)**2 for x in COUNT_SHARES),D(0))/D(len(COUNT_SHARES)-1)).sqrt()
PAY_SHARES=[sum((o["payment"] for o in ORDERS if o["category"]==c),D(0))/PAY_TOTAL for c in CAT_ORDER]
meanp=sum(PAY_SHARES,D(0))/D(len(PAY_SHARES)); pay_stdev=(sum(((x-meanp)**2 for x in PAY_SHARES),D(0))/D(len(PAY_SHARES)-1)).sqrt()
put(ws,sumrow+2,1,"订单数占比样本标准差",bold=True); put(ws,sumrow+2,2,(f"=_xlfn.STDEV.S(C{start+1}:C{start+5})",float(count_stdev)),fmt=PCT6)
put(ws,sumrow+3,1,"支付金额占比样本标准差",bold=True); put(ws,sumrow+3,2,(f"=_xlfn.STDEV.S(E{start+1}:E{start+5})",float(pay_stdev)),fmt=PCT6)
notes_row=sumrow+6
notes=[("强制方向","本题为售假强制清退；保证金罚没，不向商家退还。"),("消费者优先","退款第一顺位、确认售假赔付第二顺位，均先于平台罚没留存与商家结算。"),("风险准备","状态系数未折算部分进入90天冻结风险准备，不得支付给商家。"),("金额舍入","Decimal+ROUND_HALF_UP；逐笔保留2位后汇总。"),("百分比","统一0.000000%格式。"),("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对。"),("姊妹题区隔","7709037543706251027为主动退出协商清退，保证金方向为退还；不得套用本题罚没公式。")]
for row,(a,b) in enumerate(notes,notes_row): put(ws,row,1,a,bold=True); put(ws,row,2,b)
autowidth(ws,[28,20,20,14,12,70]); wrap_all(ws,1)

# save and independent readback
name="售假商家强制清退方案.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute key decisions from read-back evidence and order rows, not generation objects.
wsr=wv["触发与级别核验"]
assert wsr["B10"].value==92 and wsr["B11"].value==2 and wsr["B12"].value==1
assert wsr["B14"].value==LEVEL and wsr["B15"].value==1 and abs(wsr["B16"].value-0.4)<1e-8
s=wv["待结订单与结算系数"]
for row,o in enumerate(ORDERS,4):
    assert abs(max(s.cell(row,6).value-s.cell(row,7).value,0)-s.cell(row,8).value)<1e-8
    assert abs(money(D(str(s.cell(row,8).value))*D(str(s.cell(row,9).value)))-D(str(s.cell(row,11).value)))<D("0.000001")
    assert abs(money(D(str(s.cell(row,11).value))*D(str(s.cell(row,10).value)))-D(str(s.cell(row,12).value)))<D("0.000001")
    expected_comp=max(500,round(s.cell(row,6).value*3,2)) if s.cell(row,14).value=="是" else 0
    assert abs(s.cell(row,15).value-expected_comp)<1e-8
assert sum(s.cell(r,3).value for r in range(32,37))==24
assert all(wv["统计勾稽与口径说明"].cell(r,4).value==0 for r in range(4,last_check_row+1))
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
CAT_SUMMARY={}
for cat in CAT_ORDER:
    rows=[o for o in ORDERS if o["category"]==cat]
    CAT_SUMMARY[cat]=dict(description=CATEGORY_DESC[cat],count=len(rows),payment=float(sum((o["payment"] for o in rows),D(0))),refund=float(sum((o["refund"] for o in rows),D(0))),net_after_refund=float(sum((o["net"] for o in rows),D(0))),base_settlement=float(sum((o["base"] for o in rows),D(0))),weighted_settlement=float(sum((o["weighted"] for o in rows),D(0))),consumer_compensation=float(sum((o["comp"] for o in rows),D(0))))
CLOSURE_DIFFS={
 "order_category_count":sum(CAT_CNT.values())-ORDER_TOTAL,
 "counterfeit_status_count":sum(STATUS_CNT.values())-ORDER_TOTAL,
 "category_payment":sum((D(str(v["payment"])) for v in CAT_SUMMARY.values()),D(0))-PAY_TOTAL,
 "category_refund":sum((D(str(v["refund"])) for v in CAT_SUMMARY.values()),D(0))-REFUND_TOTAL,
 "category_weighted_settlement":sum((D(str(v["weighted_settlement"])) for v in CAT_SUMMARY.values()),D(0))-WEIGHTED_SETTLEMENT,
 "net_frozen_split":NET_AFTER_REFUND-WEIGHTED_SETTLEMENT-RISK_RESERVE,
 "consumer_comp_funding":COMP_TOTAL-COMP_FROM_SETTLEMENT-DEPOSIT_CONSUMER_ALLOC-COMP_UNFUNDED,
 "deposit_disposal":DEPOSIT_FORFEIT-DEPOSIT_CONSUMER_ALLOC-PLATFORM_RETAINED,
 "deposit_required":LEDGER_BALANCE-REQUIRED_DEPOSIT,
 "node_span":D((NODES[-1]["date"]-FREEZE).days)-D(90)}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS
confirmed_ratio=D(STATUS_CNT["确认售假"])/D(ORDER_TOTAL)
refund_ratio=D(REFUND_COUNT)/D(ORDER_TOTAL)
alloc_ratio=DEPOSIT_CONSUMER_ALLOC/DEPOSIT_FORFEIT
platform_ratio=PLATFORM_RETAINED/DEPOSIT_FORFEIT
reserve_ratio=RISK_RESERVE/NET_AFTER_REFUND
TODAY=date.today().isoformat()
ability_text="清退触发条件核验 \\|\\|\\| 清退级别判定 \\|\\|\\| 保证金年限系数计算 \\|\\|\\| 结算系数测算 \\|\\|\\| 净待结与保证金处置 \\|\\|\\| 流程节点编排 \\|\\|\\| 统计汇总 [7/7]"
task_md=f'''---
title: 生成商家清退方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 生成商家清退方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 生成商家清退方案 |
| 对应岗位 | 清退专员、风控运营、平台治理经理、商家运营、合规专员 |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{PLATFORM}对{MERCHANT_ID}（{SHOP_NAME}）执行售假强制清退方案生成。冻结时点为2026-11-20 09:00。任务链路为售假触发核验→三级严重级别判定→保证金年限系数与罚没→订单状态结算系数→消费者退款和赔付优先→90天节点编排→统计闭合。

## 与姊妹题区隔

- 本题是**售假强制清退**：保证金方向为100%罚没，不向商家退还。
- 姊妹题7709037543706251027是**商家主动退出协商清退**：保证金方向为按年限系数退还。
- 本题消费者退款与确认售假赔付优先于平台罚没留存和商家结算；姊妹题无售假赔付罚没口径。
- 本题节点为T+0/3/7/15/30/60/90强制处置链；不得套用协商退出的资料归档节点。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4,5,6]`。能力串保留 `[7/7]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 证据：确认售假检测{CONFIRMED_TEST_QTY}件、违规积分{EVIDENCE_SCORE}、重复售假{REPEAT_QTY}次；结论为{LEVEL}。
- 保证金：在营{TENURE_DAYS}天、完整滚动年数{FULL_YEARS}年、年限系数{pct6_text(TENURE_COEF)}，应缴/台账余额{LEDGER_BALANCE:.2f}元，罚没{DEPOSIT_FORFEIT:.2f}元。
- 订单：{ORDER_TOTAL}笔，分类A/B/D/E/U={CAT_CNT['A']}/{CAT_CNT['B']}/{CAT_CNT['D']}/{CAT_CNT['E']}/{CAT_CNT['U']}；支付总额{PAY_TOTAL:.2f}元，退款{REFUND_TOTAL:.2f}元。
- 结算：订单基准净额{BASE_SETTLEMENT_TOTAL:.2f}元，三级清退系数{LEVEL_SETTLEMENT_COEF:.6f}，清退加权待结{WEIGHTED_SETTLEMENT:.2f}元，90天风险准备{RISK_RESERVE:.2f}元。
- 消费者：确认售假订单{STATUS_CNT['确认售假']}笔，赔付{COMP_TOTAL:.2f}元；清退加权待结划转{COMP_FROM_SETTLEMENT:.2f}元，罚没保证金划转{DEPOSIT_CONSUMER_ALLOC:.2f}元，未弥补缺口{COMP_UNFUNDED:.2f}元。
- 顺位结果：平台罚没留存{PLATFORM_RETAINED:.2f}元，商家最终结算{MERCHANT_FINAL:.2f}元；消费者当前保护总额{CONSUMER_PROTECTION_TOTAL:.2f}元。
- 节点：T+90日期{NODES[-1]["date"].isoformat()}，跨度{CLOSURE_DIFFS['node_span']+90}天；公式{formula_count}个，OOXML缓存{cached}个，回读零误差。

## 产物清单

- `attachments/`（5）：附件01_清退任务书与处置规则.xlsx、附件02_售假证据与级别核验.xlsx、附件03_保证金与结算台账.xlsx、附件04_未结订单与消费者赔付清单.xlsx、附件05_90天节点与统计口径.xlsx
- `deliverables/`（1）：售假商家强制清退方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)
doc_md=f'''---
title: 生成商家清退方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 生成商家清退方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 生成商家清退方案 |
| 场景 | 售假强制清退：保证金罚没、结算系数、消费者赔付优先顺位、90天节点编排 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：清退触发条件核验、清退级别判定、保证金年限系数计算、结算系数测算、净待结与保证金处置、流程节点编排、统计汇总。
- ability_pick=[0,1,2,3,4,5,6]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-20 09:00；商家入驻日：2022-04-18；T+90终期清算日：2027-02-18。
- 证据：确认售假检测{CONFIRMED_TEST_QTY}件，30日有效投诉{QTY['complaint_cluster']}件，缺失溯源批次{QTY['missing_traceability']}个，拒不配合{QTY['obstruction']}次，12个月内重复售假{REPEAT_QTY}次。
- 级别：违规积分{EVIDENCE_SCORE}，确认售假且积分≥80，判{LEVEL}。
- 保证金：基础保证金{BASE_DEPOSIT:.2f}元；完整滚动年数{FULL_YEARS}年；年限系数{pct6_text(TENURE_COEF)}；应缴与台账余额均为{LEDGER_BALANCE:.2f}元；三级严重售假罚没比例100%。
- 结算：状态基础系数A/B/D/E/U=1.00/0.80/0.50/0.00/0.00；三级清退系数0.400000；逐笔ROUND_HALF_UP保留2位后汇总。
- 消费者优先：退款第一顺位，确认售假赔付第二顺位，平台罚没留存第三顺位，商家结算第四顺位。

## 与姊妹题 7709037543706251027 的实质区隔

| 维度 | 本题：售假强制清退 | 姊妹题：主动退出协商清退 |
|---|---|---|
| 触发性质 | 确认售假，平台强制 | 商家主动申请，双方协商 |
| 保证金方向 | 100%罚没，不向商家退还 | 按年限系数计算退还 |
| 消费者顺位 | 退款与3倍赔付优先于平台留存和商家结算 | 无售假赔付罚没，重点核对未结清算 |
| 节点结构 | T+0/3/7/15/30/60/90强制处置 | 资料归档、权限关闭与退出确认 |
| 公式禁区 | 不得出现保证金退还公式 | 不得出现售假罚没公式 |

## 关键数字（stats.json实算）

- 订单：{ORDER_TOTAL}笔；A/B/D/E/U={CAT_CNT['A']}/{CAT_CNT['B']}/{CAT_CNT['D']}/{CAT_CNT['E']}/{CAT_CNT['U']}；支付总额{PAY_TOTAL:.2f}元。
- 退款：{REFUND_COUNT}笔、{REFUND_TOTAL:.2f}元；退款订单占比{pct6_text(refund_ratio)}。
- 售假：确认售假{STATUS_CNT['确认售假']}笔、疑似售假{STATUS_CNT['疑似售假']}笔、无售假{STATUS_CNT['无售假']}笔；确认售假占比{pct6_text(confirmed_ratio)}。
- 结算：退款后冻结净额{NET_AFTER_REFUND:.2f}元；订单基准净额{BASE_SETTLEMENT_TOTAL:.2f}元；清退加权待结{WEIGHTED_SETTLEMENT:.2f}元；90天风险准备{RISK_RESERVE:.2f}元。
- 赔付：确认售假订单为{"、".join(COMP_IDS)}；赔付总额{COMP_TOTAL:.2f}元；清退加权待结划转{COMP_FROM_SETTLEMENT:.2f}元；罚没保证金划转{DEPOSIT_CONSUMER_ALLOC:.2f}元；未弥补缺口{COMP_UNFUNDED:.2f}元。
- 保证金：罚没{DEPOSIT_FORFEIT:.2f}元；消费者划转占罚没比{pct6_text(alloc_ratio)}；平台罚没留存{PLATFORM_RETAINED:.2f}元，占{pct6_text(platform_ratio)}；商家最终结算{MERCHANT_FINAL:.2f}元。
- 闭合：消费者当前保护总额{CONSUMER_PROTECTION_TOTAL:.2f}元；所有计数和资金闭合差均为0。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_清退任务书与处置规则.xlsx、附件02_售假证据与级别核验.xlsx、附件03_保证金与结算台账.xlsx、附件04_未结订单与消费者赔付清单.xlsx、附件05_90天节点与统计口径.xlsx
- deliverables/：售假商家强制清退方案.xlsx（{len(wb.sheetnames)}表）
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
    "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"entry_date":ENTRY.isoformat(),"merchant_id":MERCHANT_ID,"shop_name":SHOP_NAME,
    "evidence_score":float(EVIDENCE_SCORE),"evidence_quantities":QTY,"confirmed_test_qty":CONFIRMED_TEST_QTY,"repeat_warning_qty":REPEAT_QTY,
    "trigger_result":TRIGGER_TEXT,"clearance_level":LEVEL,"clearance_nature":"售假强制清退","deposit_direction":"罚没，不向商家退还",
    "tenure_days":TENURE_DAYS,"full_years":FULL_YEARS,"tenure_coefficient":float(TENURE_COEF),"tenure_coefficient_pct6":pct6_text(TENURE_COEF),
    "base_deposit":float(BASE_DEPOSIT),"required_deposit":float(REQUIRED_DEPOSIT),"deposit_ledger_balance":float(LEDGER_BALANCE),"deposit_required_diff":float(DEPOSIT_DIFF),
    "forfeit_rate":float(FORFEIT_RATE),"deposit_forfeit":float(DEPOSIT_FORFEIT),"deposit_refundable":float(DEPOSIT_REFUNDABLE),
    "order_total":ORDER_TOTAL,"category_counts":dict(CAT_CNT),"counterfeit_status_counts":dict(STATUS_CNT),"refund_order_count":REFUND_COUNT,
    "payment_total":float(PAY_TOTAL),"refund_total":float(REFUND_TOTAL),"net_after_refund":float(NET_AFTER_REFUND),
    "base_coefficients":{k:float(v) for k,v in BASE_COEF.items()},"level_settlement_coefficient":float(LEVEL_SETTLEMENT_COEF),
    "base_settlement_total":float(BASE_SETTLEMENT_TOTAL),"weighted_settlement_total":float(WEIGHTED_SETTLEMENT),"risk_reserve_90d":float(RISK_RESERVE),
    "compensation_ids":COMP_IDS,"compensation_order_count":len(COMP_IDS),"consumer_compensation_total":float(COMP_TOTAL),
    "compensation_from_weighted_settlement":float(COMP_FROM_SETTLEMENT),"compensation_gap_after_settlement":float(COMP_GAP_AFTER_SETTLEMENT),
    "deposit_consumer_allocation":float(DEPOSIT_CONSUMER_ALLOC),"compensation_unfunded":float(COMP_UNFUNDED),"platform_penalty_retained":float(PLATFORM_RETAINED),
    "merchant_final_settlement":float(MERCHANT_FINAL),"consumer_protection_total":float(CONSUMER_PROTECTION_TOTAL),
    "confirmed_counterfeit_ratio":float(confirmed_ratio),"confirmed_counterfeit_ratio_pct6":pct6_text(confirmed_ratio),
    "refund_order_ratio":float(refund_ratio),"refund_order_ratio_pct6":pct6_text(refund_ratio),
    "deposit_consumer_allocation_ratio":float(alloc_ratio),"deposit_consumer_allocation_ratio_pct6":pct6_text(alloc_ratio),
    "platform_retained_ratio":float(platform_ratio),"platform_retained_ratio_pct6":pct6_text(platform_ratio),
    "risk_reserve_ratio_of_net":float(reserve_ratio),"risk_reserve_ratio_of_net_pct6":pct6_text(reserve_ratio),
    "category_summary":CAT_SUMMARY,"closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
    "node_count":len(NODES),"node_offsets":[n["offset"] for n in NODES],"t90_date":NODES[-1]["date"].isoformat(),"node_span_days":(NODES[-1]["date"]-FREEZE).days,
    "category_count_share_stdev":float(count_stdev),"category_count_share_stdev_pct6":pct6_text(count_stdev),
    "category_payment_share_stdev":float(pay_stdev),"category_payment_share_stdev_pct6":pct6_text(pay_stdev),
    "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
    "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
    "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
    "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","level":LEVEL,"weighted_settlement":stats["weighted_settlement_total"],"consumer_compensation":stats["consumer_compensation_total"],"deposit_forfeit":stats["deposit_forfeit"],"merchant_final":stats["merchant_final_settlement"]},ensure_ascii=False))
