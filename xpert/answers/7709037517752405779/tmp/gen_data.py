#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037517752405779 汇总供应能力计划（棉朵BloomBaby 常规月度S&OP供应能力汇总）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037517752405779"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 11, 30)             # S&OP报告基准日
MONTHS = ["2026-12", "2027-01", "2027-02"]  # 滚动三个月窗口
# 覆盖率分档界（coverage=可供能力/需求预测）
D = lambda x: Decimal(str(x))
B_FULL, B_COV, B_TIGHT = D("1.2"), D("1.0"), D("0.9")
GRADE_NAMES = ["充裕", "基本覆盖", "覆盖不足", "缺口"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- SKU主数据与月度需求/产能 ----------
# sku: id,name,cat,unit,moq,price(采购单价元/件),own[3],out[3],pc[3],dem[3]
# own=自有产能上限(件), out=外协产能上限(件), pc=采购渠道月度上限(件), dem=需求预测(件)
SKUS = [
 ("SKU-01","有机婴儿奶粉1段","婴幼儿奶粉","罐",200,268.00,[2500,2550,2400],[510,540,460],[810,840,760],[3230,3400,3080]),
 ("SKU-02","有机婴儿奶粉2段","婴幼儿奶粉","罐",200,288.00,[2350,2400,2250],[410,430,390],[710,730,660],[2980,3140,2880]),
 ("SKU-03","婴幼儿配方奶粉3段","婴幼儿奶粉","罐",200,258.00,[1850,1900,1750],[310,330,290],[560,590,510],[2760,2950,2660]),
 ("SKU-04","弹力纸尿裤NB码","纸尿裤","包",300,45.00,[4700,4750,4500],[900,930,850],[950,980,860],[4600,4900,4300]),
 ("SKU-05","弹力纸尿裤M码","纸尿裤","包",300,48.00,[4100,4200,3900],[690,710,640],[860,880,760],[5760,5960,5210]),
 ("SKU-06","婴儿柔护湿巾","湿巾","袋",500,32.00,[2400,2450,2300],[490,510,430],[760,780,630],[3360,3510,3060]),
 ("SKU-07","婴儿高铁米粉","婴儿辅食","盒",250,38.00,[1520,1580,1420],[255,265,205],[460,490,360],[1360,1460,1260]),
 ("SKU-08","婴儿果泥吸吸袋","婴儿辅食","袋",400,22.00,[1560,1660,1460],[285,295,285],[490,560,390],[2160,2310,1960]),
 ("SKU-09","婴儿洗发沐浴二合一","婴儿洗护","瓶",150,56.00,[660,730,610],[1060,1160,960],[510,560,410],[2560,2760,2360]),
 ("SKU-10","婴儿润肤乳","婴儿洗护","瓶",150,62.00,[530,630,530],[890,990,790],[610,660,510],[2360,2560,2160]),
 ("SKU-11","孕妇DHA软胶囊","孕产营养","瓶",200,198.00,[220,270,220],[420,470,400],[1760,1960,1560],[2160,2360,1860]),
 ("SKU-12","婴儿纯棉连体衣","婴儿服饰","件",350,88.00,[440,490,390],[1560,1660,1260],[0,0,0],[2460,2660,2160]),
]
POOL = {"2026-12": 22500, "2027-01": 23200, "2027-02": 21800}  # 自有产能池月度上限(件)

def grade_of(cov):
    if cov >= B_FULL: return "充裕"
    if cov >= B_COV: return "基本覆盖"
    if cov >= B_TIGHT: return "覆盖不足"
    return "缺口"

def purch_plan(gap, moq, pc):
    """MOQ取整采购计划：ceil(gap/moq)*moq，不超过采购月度上限的MOQ最大倍数。"""
    if gap <= 0: return 0
    need = -(-gap // moq) * moq
    return min(need, (pc // moq) * moq)

# ---------- 逐单元格核算 ----------
CELLS = []   # 36行 SKU×月度
for si, (sid, name, cat, unit, moq, price, own, out, pc, dem) in enumerate(SKUS):
    for mi, m in enumerate(MONTHS):
        d, o, u, p = dem[mi], own[mi], out[mi], pc[mi]
        cappc = o + u
        gap = max(0, d - cappc)
        plan = purch_plan(gap, moq, p)
        supply = cappc + plan
        res = max(0, d - supply)
        exc = max(0, plan - gap)
        cov = D(supply) / D(d)
        nh = max(0, d - u - p)          # 需求侧自有产能需求（外协+采购满负荷后剩余）
        amt = money(D(plan) * D(str(price)))
        CELLS.append(dict(si=si, sku=sid, name=name, cat=cat, unit=unit, moq=moq,
                          price=price, month=m, d=d, own=o, out=u, pc=p,
                          cappc=cappc, gap=gap, plan=plan, supply=supply,
                          res=res, exc=exc, cov=cov, grade=grade_of(cov),
                          nh=nh, amt=amt, key=f"{sid}|{m}"))

# ---------- SKU级汇总 ----------
SKU_AGGS = []
for si, (sid, name, cat, unit, moq, price, own, out, pc, dem) in enumerate(SKUS):
    cs = [c for c in CELLS if c["si"] == si]
    td = sum(c["d"] for c in cs); ts = sum(c["supply"] for c in cs)
    tplan = sum(c["plan"] for c in cs); tres = sum(c["res"] for c in cs)
    texc = sum(c["exc"] for c in cs); tamt = sum((c["amt"] for c in cs), D("0.00"))
    cov = D(ts) / D(td)
    resmo = sum(1 for c in cs if c["res"] > 0)
    gapmo = sum(1 for c in cs if c["gap"] > 0)
    SKU_AGGS.append(dict(si=si, sku=sid, name=name, cat=cat, unit=unit, moq=moq,
                         price=price, td=td, ts=ts, tplan=tplan, tres=tres,
                         texc=texc, tamt=tamt, cov=cov, grade=grade_of(cov),
                         resmo=resmo, gapmo=gapmo))

# ---------- 月度组合与产能池 ----------
MONTH_AGGS = []
for m in MONTHS:
    cs = [c for c in CELLS if c["month"] == m]
    td = sum(c["d"] for c in cs); ts = sum(c["supply"] for c in cs)
    so = sum(c["own"] for c in cs); snh = sum(c["nh"] for c in cs)
    pool = POOL[m]
    MONTH_AGGS.append(dict(month=m, td=td, ts=ts, cov=D(ts)/D(td),
                           grade=grade_of(D(ts)/D(td)), so=so, snh=snh,
                           pool=pool, over=max(0, so - pool),
                           util=D(so)/D(pool), nh_util=D(snh)/D(pool),
                           is_over=so > pool))

# ---------- 补货建议行（产能层缺口>0的SKU×月度） ----------
PURCH = [c for c in CELLS if c["gap"] > 0]
GAP_CELLS = [c for c in CELLS if c["res"] > 0]
def purch_status(c):
    # 与核算表R列公式逐分支一致：plan=0时按pc/gap区分，无采购渠道>上限不足MOQ>无需补货
    if c["plan"] == 0:
        if c["pc"] == 0: return "无采购渠道-需扩产/外协"
        if c["gap"] > 0: return "采购上限不足MOQ-无法下单"
        return "无需补货"
    if c["res"] > 0: return "产能受限-残余缺口"
    if c["exc"] > 0: return "MOQ冗余-超配"
    return "正常补货"
for c in PURCH:
    c["status"] = purch_status(c)

# ---------- 断言与统计 ----------
assert len(SKUS) == 12 and len(CELLS) == 36 and len(PURCH) == 30 and len(GAP_CELLS) == 17
assert len(SKU_AGGS) == 12 and len(MONTH_AGGS) == 3
GC = Counter(c["grade"] for c in CELLS)
SGC = Counter(s["grade"] for s in SKU_AGGS)
assert sum(GC.values()) == 36 and sum(SGC.values()) == 12
# 边界安全：所有覆盖率距分档界≥0.004
for c in CELLS + [dict(cov=s["cov"]) for s in SKU_AGGS] + [dict(cov=m["cov"]) for m in MONTH_AGGS]:
    for b in (B_FULL, B_COV, B_TIGHT):
        assert abs(float(c["cov"]) - float(b)) > 0.004, (c.get("sku"), c.get("month"), float(c["cov"]))
# MOQ约束断言：plan为moq倍数且不超采购上限
for c in CELLS:
    if c["plan"] > 0:
        assert c["plan"] % c["moq"] == 0 and c["plan"] <= (c["pc"] // c["moq"]) * c["moq"]
        assert c["plan"] >= min(c["gap"], (c["pc"] // c["moq"]) * c["moq"]) or c["plan"] == (c["pc"] // c["moq"]) * c["moq"]
# 金额勾稽：单元格金额=plan×price
for c in CELLS:
    assert c["amt"] == money(D(c["plan"]) * D(str(c["price"])))
# 产能池超配断言：M1/M2超配、M3正常
assert [m["is_over"] for m in MONTH_AGGS] == [True, True, False]
assert MONTH_AGGS[0]["over"] == 330 and MONTH_AGGS[1]["over"] == 410 and MONTH_AGGS[2]["over"] == 0
# 分级计数
STATUS_CNT = Counter(c["status"] for c in PURCH)
RES_SKUS = [s for s in SKU_AGGS if s["cov"] < B_COV or s["resmo"] > 0]
PERSISTENT_SKUS = [s for s in SKU_AGGS if s["cov"] < B_COV]
MONTHLY_ONLY_SKUS = [s for s in SKU_AGGS if s["cov"] >= B_COV and s["resmo"] > 0]
EXC_CELLS = [c for c in CELLS if c["exc"] > 0]
TD = sum(c["d"] for c in CELLS); TS = sum(c["supply"] for c in CELLS)
TPLAN = sum(c["plan"] for c in CELLS); TRES = sum(c["res"] for c in CELLS)
TEXC = sum(c["exc"] for c in CELLS); TAMT = sum((c["amt"] for c in CELLS), D("0.00"))
print("cells=36 skus=12 purch_rows=", len(PURCH), "gap_cells=", len(GAP_CELLS))
print("cell grades:", dict(GC), "sku grades:", dict(SGC))
print("purch status:", dict(STATUS_CNT), "res_skus=", len(RES_SKUS), "exc_cells=", len(EXC_CELLS))
print("total d=%d s=%d plan=%d res=%d exc=%d amt=%s cov=%.6f" %
      (TD, TS, TPLAN, TRES, TEXC, TAMT, float(D(TS)/D(TD))))
for m in MONTH_AGGS:
    print("  month", m["month"], "d=%d s=%d cov=%.6f so=%d pool=%d over=%d nh=%d" %
          (m["td"], m["ts"], float(m["cov"]), m["so"], m["pool"], m["over"], m["snh"]))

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
        if isinstance(raw,(date,)): return float(raw.toordinal())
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'INT':lambda value: int(float(value)//1),'MOD':lambda value,divisor: float(value)%float(divisor)}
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
# 附件01：S&OP任务书与口径总则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 月度S&OP供应能力汇总任务书",["项目","内容"],[
 ["计划主体",f"{COMPANY}（品牌：{ENTITY}）供应链计划条线"],
 ["计划性质","常规月度S&OP供应能力汇总：滚动三个月窗口的分SKU供需核算与计划输出"],
 ["核算对象","12个常规SKU（婴幼儿奶粉/纸尿裤/湿巾/婴儿辅食/婴儿洗护/孕产营养/婴儿服饰）"],
 ["滚动窗口",f"报告基准日{BASE_DATE.isoformat()}后连续3个自然月：{MONTHS[0]}、{MONTHS[1]}、{MONTHS[2]}；每月滚动更新一期"],
 ["三渠道产能","自有产能、外协产能、采购渠道三渠道产能上限独立归集"],
 ["输出","《月度S&OP供应能力汇总报告.xlsx》：计划汇总总览/SKU供应能力归集/月度供需核算/覆盖率分级与缺口/补货建议/产能受限与超配风险等工作表"],
 ["与同波专项区隔","本题为常规月度全SKU供应能力汇总；半年度新品铺货与春节停工窗口评估由同波专项题承接，本题不含新品专项口径"]],
 [30,110])
sheet_table(wb,"滚动窗口与核算口径",f"{ENTITY} · 滚动窗口与核算口径",["口径项","规则","说明"],[
 ["滚动窗口",f"{MONTHS[0]}~{MONTHS[2]}共3个自然月","基准日后连续3个月，每月例会滚动一期"],
 ["月度独立核算","各月独立核算供需，不结转上月结余","滚动窗口内各月为独立测算期"],
 ["需求口径","月度需求预测（件）","取自需求计划条线滚动预测，为供需核算唯一需求分母"],
 ["确定产能上限","自有产能上限+外协产能上限","两渠道产能上限之和，单位件"],
 ["产能层缺口","max(0, 需求-确定产能上限)","确定产能无法覆盖的需求缺口"],
 ["采购计划量","产能层缺口>0时按MOQ取整，且不超过采购月度上限的MOQ最大倍数","MOQ取整规则见附件05"],
 ["可供能力","确定产能上限+采购计划量","三渠道归集后的当月可供能力上限"],
 ["覆盖率","可供能力÷需求预测","分母为当月需求预测，保留6位小数"],
 ["残余缺口","max(0, 需求-可供能力)","采购触顶或无采购渠道后仍无法满足的缺口"],
 ["MOQ冗余","max(0, 采购计划量-产能层缺口)","MOQ取整导致的超出缺口的供给量，计入超配风险"],
 ["自有产能需求","max(0, 需求-外协上限-采购上限)","需求侧对自有产能的占用需求，用于产能池核查"],
 ["采购金额","采购计划量×采购单价","采购单价取自SKU主数据，金额保留2位小数"],
 ["精度与勾稽","Decimal+ROUND_HALF_UP；金额2位、比率6位","分项合计=合计，金额勾稽差必须为0"]],
 [16,46,72])
sheet_table(wb,"三渠道产能定义",f"{ENTITY} · 三渠道产能上限定义",["渠道","上限口径","约束规则"],[
 ["自有产能","公司自有工厂分配给该SKU的月度产能上限（件）","全公司自有产能池为月度总盘子；各SKU自有产能上限合计超过产能池时构成超配风险，实际排产须在池内按优先级分配"],
 ["外协产能","外协代工厂商承诺的月度产能上限（件）","按外协合同月度上限执行，不可超出"],
 ["采购渠道","采购成品的月度供货上限（件）","受两重约束：采购计划量须为采购MOQ的整数倍，且不超过月度上限的MOQ最大倍数；月度上限不足一个MOQ时无法下单"],
 ["采购MOQ","最小起订量（件/次）","采购计划量=ceil(产能层缺口/MOQ)×MOQ，再与月度上限取小"],
 ["采购单价","元/件","用于补货建议金额测算，不改变供需核算口径"]],
 [14,52,72])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["SKU覆盖","12个SKU全覆盖","SKU级判定=12行"],
 ["月度核算","12SKU×3月=36个单元格","覆盖率分级合计=36"],
 ["缺口单元格","残余缺口>0的SKU×月度","逐格列示并汇总残余缺口合计"],
 ["补货建议","产能层缺口>0的SKU×月度","补货状态四类合计=补货行数"],
 ["SKU分级","12个SKU按三个月合计覆盖率分级","四档合计=12"],
 ["月度组合","3个月组合覆盖率","组合覆盖率<100%判定为组合缺口月"],
 ["产能池核查","3个月自有产能池","申领合计与需求合计分列，超配判定闭合"],
 ["勾稽","所有分项合计=合计，金额勾稽差=0","可供能力=确定产能+采购计划逐格成立"]],
 [18,44,52])
wb.save(os.path.join(ATT,"附件01_S&OP任务书与口径总则.xlsx"))

# 附件02：SKU主数据与月度需求预测
wb=openpyxl.Workbook(); wb.remove(wb.active)
CH_HINT=["三渠道均可用","自有+外协+采购","自有+外协+采购","自有+外协+采购","自有+外协+采购",
         "自有+外协+采购","自有+外协+采购","自有+外协+采购","外协+采购为主","外协+采购为主",
         "采购为主","无采购渠道-自有+外协"]
sheet_table(wb,"SKU主数据",f"{ENTITY} · 12个SKU主数据",["SKU编码","品名","品类","销售单位","采购MOQ（件）","采购单价（元/件）","渠道备注"],
 [[s[0],s[1],s[2],s[3],s[4],s[5],CH_HINT[i]] for i,s in enumerate(SKUS)],
 [12,30,12,10,14,16,26],{5:INT,6:NUM2},
 ["销售单位为各SKU最小计量单位（罐/包/袋/盒/瓶/件），跨SKU聚合统一按件口径；采购单价仅用于补货金额测算。"])
sheet_table(wb,"月度需求预测",f"{ENTITY} · SKU月度需求预测（滚动三个月）",
 ["期间键","SKU编码","品名","期间","需求预测（件）"],
 [[f"{s[0]}|{m}",s[0],s[1],m,s[9][mi]] for s in SKUS for mi,m in enumerate(MONTHS)],
 [16,12,30,12,16],{5:INT},
 ["需求预测取自需求计划条线滚动预测，为供需核算唯一需求分母；各月独立核算不结转。"])
sheet_table(wb,"口径说明",f"{ENTITY} · SKU主数据口径",["字段","说明"],[
 ["SKU编码","SKU-01~SKU-12共12个常规SKU，品类覆盖婴幼儿奶粉/纸尿裤/湿巾/婴儿辅食/婴儿洗护/孕产营养/婴儿服饰"],
 ["采购MOQ","最小起订量（件/次），采购计划量必须为MOQ整数倍"],
 ["采购单价","元/件，补货建议金额=采购计划量×采购单价"],
 ["渠道备注","标注各SKU主要供给渠道结构；SKU-12无采购渠道，缺口只能靠自有/外协解决"],
 ["需求预测","滚动三个月窗口月度需求，单位件"]],
 [14,110])
wb.save(os.path.join(ATT,"附件02_SKU主数据与月度需求预测.xlsx"))

# 附件03：三渠道供应能力台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"月度产能上限",f"{ENTITY} · SKU月度三渠道产能上限台账",
 ["期间键","SKU编码","品名","期间","自有产能上限（件）","外协产能上限（件）","采购渠道月度上限（件）"],
 [[f"{s[0]}|{m}",s[0],s[1],m,s[6][mi],s[7][mi],s[8][mi]] for s in SKUS for mi,m in enumerate(MONTHS)],
 [16,12,30,12,18,18,20],{5:INT,6:INT,7:INT},
 ["三渠道产能上限均为月度上限（件）；采购渠道月度上限为可下单总量上限，实际下单量还须满足MOQ倍数约束；SKU-12采购渠道上限为0表示无采购渠道。"])
sheet_table(wb,"自有产能池",f"{ENTITY} · 自有产能池月度上限",
 ["期间","产能池上限（件）","口径说明"],
 [[m,POOL[m],"全公司自有工厂月度总产能；各SKU自有产能上限合计超过产能池时构成超配风险"] for m in MONTHS],
 [12,18,72],{2:INT})
sheet_table(wb,"渠道口径说明",f"{ENTITY} · 产能台账口径",["字段","说明"],[
 ["自有产能上限","公司自有工厂分配给该SKU的月度产能额度上限（件）"],
 ["外协产能上限","外协代工厂商承诺的月度产能上限（件）"],
 ["采购渠道月度上限","采购成品月度供货上限（件）；为0表示该SKU无采购渠道"],
 ["产能池","全公司自有产能月度总盘子，用于超配风险核查"],
 ["上限vs计划","台账提供的是产能上限而非排产承诺；超出产能池的上限申领属超配风险，由计划优先级裁剪"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_三渠道供应能力台账.xlsx"))

# 附件04：覆盖率分级与缺口识别规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"覆盖率分级标准",f"{ENTITY} · 覆盖率分级标准",["覆盖率分档","判定区间","含义"],[
 ["充裕","覆盖率≥120%","可供能力显著富余，存在产能/库存冗余空间"],
 ["基本覆盖","100%≤覆盖率<120%","可供能力基本满足需求，处于合理覆盖区间"],
 ["覆盖不足","90%≤覆盖率<100%","可供能力略低于需求，需关注补货与产能弹性"],
 ["缺口","覆盖率<90%","可供能力明显不足，构成缺口需优先处置"]],
 [14,26,72])
sheet_table(wb,"缺口识别规则",f"{ENTITY} · 缺口识别规则",["判定项","规则","说明"],[
 ["产能层缺口","max(0, 需求-自有产能-外协产能)","确定产能无法覆盖的需求缺口，是采购建议的触发条件"],
 ["残余缺口","max(0, 需求-可供能力)","采购计划落地后仍无法满足的缺口；残余缺口>0的SKU×月度计入缺口单元格"],
 ["缺口单元格","残余缺口>0","逐格列示SKU、期间、需求、可供能力与残余缺口"],
 ["SKU产能受限","SKU三个月合计覆盖率<100%，或存在≥1个月度残余缺口","持续性产能不足或月度缺口并存，列入产能受限清单"],
 ["月度组合覆盖率","当月全部SKU可供能力合计÷需求合计","组合覆盖率<100%判定为组合缺口月，需在总览中提示"],
 ["分级对象","36个SKU×月度单元格+12个SKU合计+3个月组合","三层分级口径一致，界值相同"]],
 [18,52,72])
sheet_table(wb,"统计口径",f"{ENTITY} · 分级与缺口统计口径",["项目","口径","闭合要求"],[
 ["单元格分级","36格四档分级","合计=36"],
 ["SKU分级","12个SKU四档分级","合计=12"],
 ["缺口单元格","残余缺口>0的SKU×月度","与月度供需核算残余缺口列一致"],
 ["组合覆盖","3个月组合覆盖率","与月度供需核算汇总一致"],
 ["勾稽","分项合计=合计","覆盖率=可供能力÷需求逐格成立"]],
 [18,44,52])
wb.save(os.path.join(ATT,"附件04_覆盖率分级与缺口识别规则.xlsx"))

# 附件05：MOQ补货与产能风险规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"MOQ补货规则",f"{ENTITY} · MOQ约束补货规则",["规则项","规则","说明"],[
 ["触发条件","产能层缺口>0","确定产能无法覆盖需求时才触发采购建议"],
 ["MOQ取整","采购计划量=ceil(产能层缺口/MOQ)×MOQ","向上取整到MOQ整数倍，可能产生冗余"],
 ["月度上限","采购计划量≤采购月度上限的MOQ最大倍数","上限不足一个MOQ时无法下单"],
 ["最终取值","min(MOQ取整量, 月度上限MOQ最大倍数)","双重约束同时满足"],
 ["补货金额","采购计划量×采购单价","采购单价取自SKU主数据，金额保留2位小数"],
 ["无采购渠道","采购月度上限=0","采购计划量=0，缺口只能靠自有/外协产能解决"]],
 [18,52,72])
sheet_table(wb,"补货建议状态判定",f"{ENTITY} · 补货建议状态判定矩阵",["补货状态","适用条件","处置建议"],[
 ["产能受限-残余缺口","采购计划量>0且残余缺口>0","采购触顶仍缺口：协调外协增产/自有产能调拨/需求降级，列入产能受限清单"],
 ["MOQ冗余-超配","采购计划量>产能层缺口","MOQ取整导致超出缺口的供给：建议拆单合并下单或延迟部分采购，计入超配风险"],
 ["无采购渠道-需扩产/外协","采购月度上限=0且产能层缺口>0","无采购渠道SKU：只能通过自有产能扩容或外协协调弥补缺口"],
 ["采购上限不足MOQ-无法下单","采购月度上限>0但不足一个MOQ","月度上限无法满足最小起订量：需与供应商协商拆分或调整上限"],
 ["正常补货","采购计划量>0且残余缺口=0且MOQ冗余=0","按建议量下单并纳入到货跟踪"]],
 [22,52,72])
sheet_table(wb,"产能受限与超配判定",f"{ENTITY} · 产能受限与超配风险判定",["判定项","规则","说明"],[
 ["SKU产能受限","SKU合计覆盖率<100%或存在月度残余缺口","列入产能受限清单，给出处置建议"],
 ["自有产能池超配","当月各SKU自有产能上限合计>产能池上限","产能池被超额申领：超配量=上限合计-产能池，需按优先级裁剪；连续超配月需扩产评估"],
 ["自有产能池紧平衡","上限合计≤产能池但利用率≥95%","产能池接近满负荷，提示产能弹性不足风险"],
 ["MOQ冗余超配","单元格MOQ冗余=采购计划量-产能层缺口>0","MOQ取整造成的超额供给，按SKU汇总冗余量"],
 ["组合缺口月","月度组合覆盖率<100%","全SKU层面供不应求，需在总览中提示并联动缺口清单"]],
 [20,52,72])
sheet_table(wb,"统计口径",f"{ENTITY} · 风险与补货统计口径",["项目","口径","闭合要求"],[
 ["补货行数","产能层缺口>0的SKU×月度","补货状态四类合计=补货行数"],
 ["缺口单元格","残余缺口>0","与月度供需核算残余缺口列一致"],
 ["产能池核查","3个月产能池","超配判定与超配量闭合"],
 ["SKU受限","产能受限SKU清单","与SKU分级及缺口判定一致"],
 ["勾稽","分项合计=合计，金额勾稽差=0","采购金额=计划量×单价逐格成立"]],
 [18,44,52])
wb.save(os.path.join(ATT,"附件05_MOQ补货与产能风险规则矩阵.xlsx"))

# ---------- deliverable ----------
NK = "月度供需核算"; NKP = "计算底稿"; NKJ = "SKU供应能力归集"; NKF = "覆盖率分级与缺口"
NKC = "补货建议"; NKR = "产能受限与超配风险"; NKG = "计划汇总总览"
GB, GC_, GT = f"'{NKG}'!$B$20", f"'{NKG}'!$B$21", f"'{NKG}'!$B$22"   # 分档界参数单元格
def nrow(c): return 4 + c["si"] * 3 + MONTHS.index(c["month"])
def arow(s): return 4 + s["si"]
GRADE_F = (f'=IF(M{{r}}>={GB},"充裕",IF(M{{r}}>={GC_},"基本覆盖",IF(M{{r}}>={GT},"覆盖不足","缺口")))')

wb=openpyxl.Workbook(); ws=wb.active; ws.title=NKG
ws.cell(1,1,f"{ENTITY} · 月度S&OP供应能力汇总报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"报告基准日",BASE_DATE,"yyyy-mm-dd"),(4,"滚动窗口月数",3,INT),(5,"SKU数",("=COUNTA('SKU供应能力归集'!$A$4:$A$15)",12),INT),
 (6,"月度核算单元格数",("=COUNTA('月度供需核算'!$A$4:$A$39)",36),INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True)
    if isinstance(val,tuple): put(ws,row,2,val,fmt=fmt)
    else: put(ws,row,2,val,fmt=fmt)
# 分档界参数区：B20=1.2(充裕) B21=1.0(基本覆盖) B22=0.9(覆盖不足)，被分级公式唯一引用
put(ws,18,1,"覆盖率分档界（比率口径，唯一事实源）",bold=True); ws.merge_cells("A18:C18")
for j,h in enumerate(["分档","界值","判定规则"],1): put(ws,19,j,h,bold=True,fill=HDR)
band_defs=[("充裕",1.2,"覆盖率≥120%"),("基本覆盖",1.0,"100%≤覆盖率<120%"),("覆盖不足",0.9,"90%≤覆盖率<100%"),("缺口","—","覆盖率<90%")]
for i,(g,b,note) in enumerate(band_defs,20):
    put(ws,i,1,g); put(ws,i,2,float(b) if b is not None and b != "—" else "—",fmt=PCT6 if b not in (None,"—") else None); put(ws,i,3,note)
# KPI 汇总区
put(ws,26,1,"模块",bold=True,fill=HDR); put(ws,26,2,"结果",bold=True,fill=HDR); put(ws,26,3,"依据",bold=True,fill=HDR)
S_,E_,X_ = f"'{NKJ}'", f"'{NK}'", f"'{NKF}'"
kpis=[
 ["SKU数",("=COUNTA('SKU供应能力归集'!$A$4:$A$15)",12),"12个常规SKU全覆盖"],
 ["月度核算单元格数",("=COUNTA('月度供需核算'!$A$4:$A$39)",36),"12SKU×3月"],
 ["补货建议行数",("=COUNTA('补货建议'!$A$4:$A$33)",len(PURCH)),"产能层缺口>0的SKU×月度"],
 ["缺口单元格数",("=SUM('月度供需核算'!$T$4:$T$39)",len(GAP_CELLS)),"残余缺口>0"],
 ["组合缺口月数",("=COUNTIF('覆盖率分级与缺口'!$L$43:$L$45,\"组合缺口月\")",sum(1 for m in MONTH_AGGS if m["cov"]<B_COV)),"月度组合覆盖率<100%"],
 ["需求预测合计",("=SUM('月度供需核算'!$D$4:$D$39)",int(TD)),"36单元格合计，件"],
 ["可供能力合计",("=SUM('月度供需核算'!$L$4:$L$39)",int(TS)),"三渠道归集，件"],
 ["组合覆盖率",("=IF(SUM('月度供需核算'!$D$4:$D$39)=0,0,SUM('月度供需核算'!$L$4:$L$39)/SUM('月度供需核算'!$D$4:$D$39))",float(D(TS)/D(TD))),"总可供÷总需求"],
 ["采购计划合计",("=SUM('月度供需核算'!$H$4:$H$39)",int(TPLAN)),"MOQ约束后，件"],
 ["采购金额合计",("=SUM('月度供需核算'!$S$4:$S$39)",f2(TAMT)),"计划量×单价，元"],
 ["残余缺口合计",("=SUM('月度供需核算'!$O$4:$O$39)",int(TRES)),"无法满足需求，件"],
 ["MOQ冗余合计",("=SUM('月度供需核算'!$P$4:$P$39)",int(TEXC)),"超配供给，件"],
 ["SKU-充裕",(f'=COUNTIF({S_}!$N$4:$N$15,"充裕")',SGC["充裕"]),"SKU分级"],
 ["SKU-基本覆盖",(f'=COUNTIF({S_}!$N$4:$N$15,"基本覆盖")',SGC["基本覆盖"]),"SKU分级"],
 ["SKU-覆盖不足",(f'=COUNTIF({S_}!$N$4:$N$15,"覆盖不足")',SGC["覆盖不足"]),"SKU分级"],
 ["SKU-缺口",(f'=COUNTIF({S_}!$N$4:$N$15,"缺口")',SGC["缺口"]),"SKU分级"],
 ["单元格-充裕",(f'=COUNTIF({X_}!$N$4:$N$39,"充裕")',GC["充裕"]),"36格分级"],
 ["单元格-基本覆盖",(f'=COUNTIF({X_}!$N$4:$N$39,"基本覆盖")',GC["基本覆盖"]),"36格分级"],
 ["单元格-覆盖不足",(f'=COUNTIF({X_}!$N$4:$N$39,"覆盖不足")',GC["覆盖不足"]),"36格分级"],
 ["单元格-缺口",(f'=COUNTIF({X_}!$N$4:$N$39,"缺口")',GC["缺口"]),"36格分级"],
 ["产能受限SKU数",(f'=COUNTIF({S_}!$S$4:$S$15,"产能受限")+COUNTIF({S_}!$S$4:$S$15,"月度缺口")',len(RES_SKUS)),"持续性+月度缺口"],
 ["自有产能池超配月数",("=COUNTIF('产能受限与超配风险'!$G$15:$G$17,\"超配风险\")",sum(1 for m in MONTH_AGGS if m["is_over"])),"上限申领>产能池"],
 ["自有产能池超配量合计",("=SUM('产能受限与超配风险'!$H$15:$H$17)",sum(m["over"] for m in MONTH_AGGS)),"件"],
 ["MOQ冗余单元格数",("=SUM('月度供需核算'!$U$4:$U$39)",len(EXC_CELLS)),"冗余>0"],
 ["MOQ冗余涉及SKU数",("=SUM('SKU供应能力归集'!$T$4:$T$15)",sum(1 for s in SKU_AGGS if s["texc"]>0)),"冗余合计>0"],
 ["最低月度组合覆盖率",("=MIN('覆盖率分级与缺口'!$D$43:$D$45)",float(min(m["cov"] for m in MONTH_AGGS))),"PCT6"],
 ["最高SKU覆盖率",(f"=MAX({S_}!$M$4:$M$15)",float(max(s["cov"] for s in SKU_AGGS))),"PCT6"],
 ["最低SKU覆盖率",(f"=MIN({S_}!$M$4:$M$15)",float(min(s["cov"] for s in SKU_AGGS))),"PCT6"],
]
for i,row in enumerate(kpis,27):
    for j,v in enumerate(row,1):
        fmt=None
        if j==2:
            if i in (34,52,53,54): fmt=PCT6
            elif i==36: fmt=NUM2
            else: fmt=INT
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,20,60]); wrap_all(ws,1)

# SKU供应能力归集
ws=wb.create_sheet(NKJ)
ws.cell(1,1,f"{ENTITY} · 12个SKU供应能力归集（滚动三个月）").font=TF; ws.merge_cells("A1:U1")
dh=["SKU编码","品名","品类","销售单位","采购MOQ（件）","采购单价（元/件）","三个月需求合计","自有产能合计","外协产能合计","采购上限合计","采购计划合计","可供能力合计","覆盖率","SKU分级","残余缺口合计","MOQ冗余合计","采购金额合计（元）","缺口月数","受限标记","冗余标记"]
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
for i,s in enumerate(SKU_AGGS):
    r=4+i; own_s=sum(c["own"] for c in CELLS if c["si"]==s["si"]); out_s=sum(c["out"] for c in CELLS if c["si"]==s["si"]); pc_s=sum(c["pc"] for c in CELLS if c["si"]==s["si"])
    flag = "产能受限" if s["cov"]<B_COV else ("月度缺口" if s["resmo"]>0 else "—")
    vals=[s["sku"],
      (f"=VLOOKUP($A{r},'{NKP}'!$A$5:$G$16,2,FALSE)",s["name"]),
      s["cat"],s["unit"],
      (f"=VLOOKUP($A{r},'{NKP}'!$A$5:$G$16,5,FALSE)",s["moq"]),
      (f"=VLOOKUP($A{r},'{NKP}'!$A$5:$G$16,6,FALSE)",s["price"]),
      (f"=SUMIFS('{NK}'!$D$4:$D$39,'{NK}'!$A$4:$A$39,$A{r})",s["td"]),
      (f"=SUMIFS('{NK}'!$E$4:$E$39,'{NK}'!$A$4:$A$39,$A{r})",own_s),
      (f"=SUMIFS('{NK}'!$F$4:$F$39,'{NK}'!$A$4:$A$39,$A{r})",out_s),
      (f"=SUMIFS('{NK}'!$G$4:$G$39,'{NK}'!$A$4:$A$39,$A{r})",pc_s),
      (f"=SUMIFS('{NK}'!$H$4:$H$39,'{NK}'!$A$4:$A$39,$A{r})",s["tplan"]),
      (f"=SUMIFS('{NK}'!$L$4:$L$39,'{NK}'!$A$4:$A$39,$A{r})",s["ts"]),
      (f"=IF(G{r}=0,0,L{r}/G{r})",float(s["cov"])),
      (GRADE_F.format(r=r).replace("M{r}","M"+str(r)),s["grade"]),
      (f"=SUMIFS('{NK}'!$O$4:$O$39,'{NK}'!$A$4:$A$39,$A{r})",s["tres"]),
      (f"=SUMIFS('{NK}'!$P$4:$P$39,'{NK}'!$A$4:$A$39,$A{r})",s["texc"]),
      (f"=SUMIFS('{NK}'!$S$4:$S$39,'{NK}'!$A$4:$A$39,$A{r})",f2(s["tamt"])),
      (f"=SUMIFS('{NK}'!$T$4:$T$39,'{NK}'!$A$4:$A$39,$A{r})",s["resmo"]),
      flag,
      (f"=IF(P{r}>0,1,0)",1 if s["texc"]>0 else 0)]
    fmts={5:INT,6:NUM2,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:PCT6,15:INT,16:INT,17:NUM2,18:INT,20:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,17,1,"校验汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
dchecks=[
 ("SKU覆盖率合计",f"=SUM(M4:M15)",float(sum(s["cov"] for s in SKU_AGGS)),f"=SUM(M4:M15)",float(sum(s["cov"] for s in SKU_AGGS)),PCT6,"12个SKU覆盖率加总"),
 ("缺口月数合计","=SUM(R4:R15)",sum(s["resmo"] for s in SKU_AGGS),"=SUM('月度供需核算'!$T$4:$T$39)",sum(s["resmo"] for s in SKU_AGGS),INT,"与缺口单元格数一致"),
 ("采购金额合计","=SUM(Q4:Q15)",float(f2(TAMT)),"=SUM('月度供需核算'!$S$4:$S$39)",float(f2(TAMT)),NUM2,"金额勾稽"),
 ("产能受限SKU数",'=COUNTIF(S4:S15,"产能受限")+COUNTIF(S4:S15,"月度缺口")',len(RES_SKUS),f"=COUNTA('{NKR}'!$A$5:$A$11)",len(RES_SKUS),INT,f"受限={len(PERSISTENT_SKUS)}持续性+{len(MONTHLY_ONLY_SKUS)}月度缺口"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(dchecks,19):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INTG); put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,26,12,10,14,14,13,13,13,13,13,13,12,12,13,13,16,10,12,10,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# 月度供需核算
ws=wb.create_sheet(NK)
ws.cell(1,1,f"{ENTITY} · SKU×月度供需核算（{MONTHS[0]}~{MONTHS[2]}）").font=TF; ws.merge_cells("A1:V1")
nh2=["SKU编码","品名","期间","需求预测（件）","自有产能上限","外协产能上限","采购渠道上限","采购计划量","采购单价","确定产能上限","产能层缺口","可供能力","覆盖率","覆盖率分级","残余缺口","MOQ冗余","自有产能需求","补货状态","采购金额（元）","缺口标记","冗余标记","补货标记"]
for j,h in enumerate(nh2,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
for i,c in enumerate(CELLS):
    r=4+i; key=f'"{c["key"]}"'
    vals=[c["sku"],
      (f"=VLOOKUP($A{r},'{NKP}'!$A$5:$G$16,2,FALSE)",c["name"]),
      c["month"],
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,4,FALSE)",c["d"]),
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,5,FALSE)",c["own"]),
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,6,FALSE)",c["out"]),
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,7,FALSE)",c["pc"]),
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,8,FALSE)",c["plan"]),
      (f"=VLOOKUP({key},'{NKP}'!$A$21:$I$56,9,FALSE)",c["price"]),
      (f"=E{r}+F{r}",c["cappc"]),
      (f"=MAX(0,D{r}-J{r})",c["gap"]),
      (f"=J{r}+H{r}",c["supply"]),
      (f"=L{r}/D{r}",float(c["cov"])),
      (GRADE_F.format(r=r),c["grade"]),
      (f"=MAX(0,D{r}-L{r})",c["res"]),
      (f"=MAX(0,H{r}-K{r})",c["exc"]),
      (f"=MAX(0,D{r}-F{r}-G{r})",c["nh"]),
      (f'=IF(H{r}=0,IF(G{r}=0,"无采购渠道-需扩产/外协",IF(K{r}>0,"采购上限不足MOQ-无法下单","无需补货")),IF(O{r}>0,"产能受限-残余缺口",IF(P{r}>0,"MOQ冗余-超配","正常补货")))',c["status"] if "status" in c else purch_status(c)),
      (f"=H{r}*I{r}",f2(c["amt"])),
      (f"=IF(O{r}>0,1,0)",1 if c["res"]>0 else 0),
      (f"=IF(P{r}>0,1,0)",1 if c["exc"]>0 else 0),
      (f"=IF(K{r}>0,1,0)",1 if c["gap"]>0 else 0)]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:NUM2,10:INT,11:INT,12:INT,13:PCT6,15:INT,16:INT,17:INT,19:NUM2,20:INT,21:INT,22:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,41,1,"合计",bold=True)
tot=[(4,"=SUM(D4:D39)",int(TD),INT),(8,"=SUM(H4:H39)",int(TPLAN),INT),(12,"=SUM(L4:L39)",int(TS),INT),
     (15,"=SUM(O4:O39)",int(TRES),INT),(16,"=SUM(P4:P39)",int(TEXC),INT),(19,"=SUM(S4:S39)",f2(TAMT),NUM2),
     (20,"=SUM(T4:T39)",len(GAP_CELLS),INT),(21,"=SUM(U4:U39)",len(EXC_CELLS),INT),(22,"=SUM(V4:V39)",len(PURCH),INT)]
for col,f,ev,fmt in tot: put(ws,41,col,(f,ev),fmt=fmt,bold=True)
put(ws,43,1,"台账闭合校验",bold=True); ws.merge_cells("A43:F43")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,44,j,h,bold=True,fill=HDR)
vchecks=[
 ("月度核算行数","=COUNTA(A4:A39)",36,"=36",36,INT,"12SKU×3月"),
 ("补货标记行数","=SUM(V4:V39)",len(PURCH),f"=COUNTA('{NKC}'!$A$4:$A$33)",len(PURCH),INT,"补货行=缺口单元格触发"),
 ("缺口标记行数","=SUM(T4:T39)",len(GAP_CELLS),f"=COUNTA('{NKF}'!$A$49:$A$65)",len(GAP_CELLS),INT,"缺口清单行数一致"),
 ("冗余标记行数","=SUM(U4:U39)",len(EXC_CELLS),"=SUM('月度供需核算'!$U$4:$U$39)",len(EXC_CELLS),INT,"冗余单元格"),
 ("需求合计","=D41",int(TD),f"=SUM('{NKJ}'!$G$4:$G$15)",int(TD),INT,"SKU归集=月度核算"),
 ("可供能力合计","=L41",int(TS),f"=SUM('{NKJ}'!$L$4:$L$15)",int(TS),INT,"SKU归集=月度核算"),
 ("采购金额合计","=S41",float(f2(TAMT)),f"=SUM('{NKJ}'!$Q$4:$Q$15)",float(f2(TAMT)),NUM2,"金额勾稽"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(vchecks,45):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[11,26,10,14,14,14,14,13,11,13,12,12,10,12,12,11,13,20,14,10,10,11,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# 覆盖率分级与缺口
CELL_SRC_ROW={c["key"]:4+i for i,c in enumerate(CELLS)}
ws=wb.create_sheet(NKF)
ws.cell(1,1,f"{ENTITY} · 覆盖率分级与缺口识别").font=TF; ws.merge_cells("A1:N1")
fh=["SKU编码","品名","期间","需求预测（件）","自有产能上限","外协产能上限","采购渠道上限","采购计划量","确定产能上限","可供能力","覆盖率","残余缺口","缺口标记","覆盖率分级"]
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=38
for i,c in enumerate(CELLS):
    r=4+i; sr=CELL_SRC_ROW[c["key"]]
    vals=[
      (f"='{NK}'!A{sr}",c["sku"]),(f"='{NK}'!B{sr}",c["name"]),(f"='{NK}'!C{sr}",c["month"]),
      (f"='{NK}'!D{sr}",c["d"]),(f"='{NK}'!E{sr}",c["own"]),(f"='{NK}'!F{sr}",c["out"]),
      (f"='{NK}'!G{sr}",c["pc"]),(f"='{NK}'!H{sr}",c["plan"]),(f"='{NK}'!J{sr}",c["cappc"]),
      (f"='{NK}'!L{sr}",c["supply"]),(f"='{NK}'!M{sr}",float(c["cov"])),
      (f"='{NK}'!O{sr}",c["res"]),(f"=IF(L{r}>0,1,0)",1 if c["res"]>0 else 0),
      (f"='{NK}'!N{sr}",c["grade"])]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:PCT6,12:INT,13:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,41,1,"月度组合覆盖率与缺口判定",bold=True); ws.merge_cells("A41:L41")
mh=["期间","需求合计","可供能力合计","组合覆盖率","组合分级","残余缺口合计","采购计划合计","自有申领合计","产能池上限","产能池超配量","产能池判定","组合判定"]
for j,h in enumerate(mh,1): put(ws,42,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTH_AGGS):
    r=43+i
    pool_status="超配风险" if m["is_over"] else ("紧平衡" if m["util"]>=D("0.95") else "正常")
    vals=[m["month"],
      (f"=SUMIFS('{NK}'!$D$4:$D$39,'{NK}'!$C$4:$C$39,$A{r})",m["td"]),
      (f"=SUMIFS('{NK}'!$L$4:$L$39,'{NK}'!$C$4:$C$39,$A{r})",m["ts"]),
      (f"=IF(B{r}=0,0,C{r}/B{r})",float(m["cov"])),
      (f'=IF(D{r}>={GB},"充裕",IF(D{r}>={GC_},"基本覆盖",IF(D{r}>={GT},"覆盖不足","缺口")))',m["grade"]),
      (f"=SUMIFS('{NK}'!$O$4:$O$39,'{NK}'!$C$4:$C$39,$A{r})",sum(c["res"] for c in CELLS if c["month"]==m["month"])),
      (f"=SUMIFS('{NK}'!$H$4:$H$39,'{NK}'!$C$4:$C$39,$A{r})",sum(c["plan"] for c in CELLS if c["month"]==m["month"])),
      (f"=SUMIFS('{NK}'!$E$4:$E$39,'{NK}'!$C$4:$C$39,$A{r})",m["so"]),
      (f"=VLOOKUP($A{r},'{NKP}'!$A$60:$B$62,2,FALSE)",m["pool"]),
      (f"=MAX(0,H{r}-I{r})",m["over"]),pool_status,
      (f'=IF(D{r}<{GC_},"组合缺口月","组合覆盖月")',"组合缺口月" if m["cov"]<B_COV else "组合覆盖月")]
    fmts={2:INT,3:INT,4:PCT6,6:INT,7:INT,8:INT,9:INT,10:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,47,1,"缺口单元格清单（残余缺口>0）",bold=True); ws.merge_cells("A47:J47")
gh=["SKU编码","品名","期间","需求预测","可供能力","覆盖率","覆盖率分级","残余缺口","主要原因","处置建议"]
for j,h in enumerate(gh,1): put(ws,48,j,h,bold=True,fill=HDR)
def gap_reason(c):
    if c["pc"]==0: return "无采购渠道，自有+外协确定产能不足"
    if c["plan"]==0: return "采购月度上限不足一个MOQ，无法下单"
    return "采购计划触及月度上限，仍存在残余缺口"
def gap_action(c):
    if c["pc"]==0: return "优先协调自有产能扩排与外协增量，必要时执行需求降级"
    if c["plan"]==0: return "与供应商协商拆分MOQ或提高月度上限，同步评估外协替补"
    return "按SKU优先级调配自有/外协产能，并在下期滚动窗口回补"
for i,c in enumerate(GAP_CELLS):
    r=49+i; sr=CELL_SRC_ROW[c["key"]]
    vals=[(f"='{NK}'!A{sr}",c["sku"]),(f"='{NK}'!B{sr}",c["name"]),(f"='{NK}'!C{sr}",c["month"]),
          (f"='{NK}'!D{sr}",c["d"]),(f"='{NK}'!L{sr}",c["supply"]),(f"='{NK}'!M{sr}",float(c["cov"])),
          (f"='{NK}'!N{sr}",c["grade"]),(f"='{NK}'!O{sr}",c["res"]),gap_reason(c),gap_action(c)]
    fmts={4:INT,5:INT,6:PCT6,8:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,68,1,"覆盖率四级分级闭合校验",bold=True); ws.merge_cells("A68:G68")
for j,h in enumerate(["层级","充裕","基本覆盖","覆盖不足","缺口","合计","闭合结果"],1): put(ws,69,j,h,bold=True,fill=HDR)
closure_rows=[
 ("SKU×月度单元格","N4:N39",36,GC),
 ("SKU三个月合计",f"'{NKJ}'!N4:N15",12,SGC),
 ("月度组合","E43:E45",3,Counter(m["grade"] for m in MONTH_AGGS)),
]
for i,(label,rng,total,cnt) in enumerate(closure_rows,70):
    if "!" in rng:
        refs={g:f'COUNTIF({rng},"{g}")' for g in GRADE_NAMES}
    else:
        refs={g:f'COUNTIF({rng},"{g}")' for g in GRADE_NAMES}
    vals=[label]+[(f"={refs[g]}",cnt[g]) for g in GRADE_NAMES]
    vals += [(f"=SUM(B{i}:E{i})",total),(f'=IF(F{i}={total},"通过","失败")',"通过")]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if 2<=j<=6 else None)
autowidth(ws,[12,26,11,13,13,13,13,13,13,13,12,11,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 补货建议
ws=wb.create_sheet(NKC)
ws.cell(1,1,f"{ENTITY} · MOQ约束下补货建议（产能层缺口>0）").font=TF; ws.merge_cells("A1:R1")
ph=["SKU编码","品名","期间","需求预测","确定产能上限","产能层缺口","采购MOQ","采购上限","MOQ取整需求","上限内最大可下单","采购计划量","采购单价","采购金额（元）","残余缺口","MOQ冗余","补货状态","风险归因","建议动作"]
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
def ceil_to_moq(gap,moq): return -(-gap//moq)*moq
def purch_reason(status):
    return {"产能受限-残余缺口":"采购月度上限触顶，三渠道可供能力仍低于需求",
            "MOQ冗余-超配":"MOQ向上取整使采购计划量超过产能层缺口",
            "无采购渠道-需扩产/外协":"采购渠道月度上限为0，缺口无法通过采购解决",
            "采购上限不足MOQ-无法下单":"采购月度上限低于一个MOQ，按规则不能下单",
            "正常补货":"MOQ取整后正好覆盖缺口，无残余缺口或冗余"}[status]
def purch_action(status):
    return {"产能受限-残余缺口":"先按上限下单，再协调外协增产、自有产能调拨和需求降级",
            "MOQ冗余-超配":"评估拆单、跨月合并下单或延后尾数采购，避免库存超配",
            "无采购渠道-需扩产/外协":"提交自有产能扩排与外协增量申请，并标记高风险缺口",
            "采购上限不足MOQ-无法下单":"与供应商协商拆MOQ或提高月度上限，否则转入外协替补",
            "正常补货":"按建议量下单并纳入到货跟踪"}[status]
for i,c in enumerate(PURCH):
    r=4+i; sr=CELL_SRC_ROW[c["key"]]
    raw_need=ceil_to_moq(c["gap"],c["moq"]); cap_moq=(c["pc"]//c["moq"])*c["moq"]
    status=c["status"]
    vals=[
      (f"='{NK}'!A{sr}",c["sku"]),(f"='{NK}'!B{sr}",c["name"]),(f"='{NK}'!C{sr}",c["month"]),
      (f"='{NK}'!D{sr}",c["d"]),(f"='{NK}'!J{sr}",c["cappc"]),(f"='{NK}'!K{sr}",c["gap"]),
      (f"=VLOOKUP($A{r},'{NKP}'!$A$5:$G$16,5,FALSE)",c["moq"]),
      (f"='{NK}'!G{sr}",c["pc"]),
      (f"=INT((F{r}+G{r}-1)/G{r})*G{r}",raw_need),
      (f"=INT(H{r}/G{r})*G{r}",cap_moq),
      (f"=MIN(I{r},J{r})",c["plan"]),
      (f"='{NK}'!I{sr}",c["price"]),
      (f"=K{r}*L{r}",f2(c["amt"])),
      (f"='{NK}'!O{sr}",c["res"]),(f"='{NK}'!P{sr}",c["exc"]),(f"='{NK}'!R{sr}",status),
      purch_reason(status),purch_action(status)]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2,13:NUM2,14:INT,15:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,35,1,"补货状态汇总",bold=True); ws.merge_cells("A35:F35")
for j,h in enumerate(["补货状态","行数","行数占比","采购计划量","采购金额（元）","处置重点"],1): put(ws,36,j,h,bold=True,fill=HDR)
status_order=["产能受限-残余缺口","MOQ冗余-超配","无采购渠道-需扩产/外协","采购上限不足MOQ-无法下单","正常补货"]
for i,status in enumerate(status_order,37):
    cnt=STATUS_CNT[status]
    qty=sum(c["plan"] for c in PURCH if c["status"]==status)
    amt=sum((c["amt"] for c in PURCH if c["status"]==status),D("0.00"))
    vals=[status,(f'=COUNTIF(P4:P33,"{status}")',cnt),(f"=B{i}/{len(PURCH)}",cnt/len(PURCH)),
          (f'=SUMIF(P4:P33,"{status}",K4:K33)',qty),(f'=SUMIF(P4:P33,"{status}",M4:M33)',f2(amt)),purch_action(status)]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (2,4) else PCT6 if j==3 else NUM2 if j==5 else None)
tr=37+len(status_order)
put(ws,tr,1,"合计",bold=True)
for col,f,ev,fmt in [(2,"=SUM(B37:B41)",len(PURCH),INT),(3,f"=B{tr}/{len(PURCH)}",1.0,PCT6),
                     (4,"=SUM(D37:D41)",int(TPLAN),INT),(5,"=SUM(E37:E41)",f2(TAMT),NUM2)]:
    put(ws,tr,col,(f,ev),fmt=fmt,bold=True)
put(ws,45,1,"补货勾稽校验",bold=True); ws.merge_cells("A45:F45")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,46,j,h,bold=True,fill=HDR)
pchecks=[
 ("补货建议行数","=COUNTA(A4:A33)",len(PURCH),f"=SUM('{NK}'!$V$4:$V$39)",len(PURCH),INT,"产能层缺口>0行数"),
 ("采购计划量合计","=SUM(K4:K33)",int(TPLAN),f"='{NK}'!H41",int(TPLAN),INT,"建议表=月度核算"),
 ("采购金额合计","=SUM(M4:M33)",float(f2(TAMT)),f"='{NK}'!S41",float(f2(TAMT)),NUM2,"金额勾稽差=0"),
 ("残余缺口合计","=SUM(N4:N33)",int(TRES),f"='{NK}'!O41",int(TRES),INT,"采购后仍缺口"),
 ("MOQ冗余合计","=SUM(O4:O33)",int(TEXC),f"='{NK}'!P41",int(TEXC),INT,"MOQ超配量"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(pchecks,47):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,26,11,12,13,12,11,11,13,15,12,11,14,11,11,20,42,58]); wrap_all(ws,1); ws.freeze_panes="A4"

# 产能受限与超配风险
ws=wb.create_sheet(NKR)
ws.cell(1,1,f"{ENTITY} · 产能受限与超配风险识别").font=TF; ws.merge_cells("A1:K1")
put(ws,3,1,"产能受限SKU清单（三个月合计覆盖率<100%或存在月度残余缺口）",bold=True); ws.merge_cells("A3:K3")
rh=["SKU编码","品名","SKU分级","需求合计","可供能力合计","覆盖率","残余缺口合计","缺口月数","受限类型","主要风险","处置建议"]
for j,h in enumerate(rh,1): put(ws,4,j,h,bold=True,fill=HDR)
def risk_type(s):
    if s["cov"]<B_COV: return "持续性产能受限"
    return "月度残余缺口"
def risk_cause(s):
    if s["cov"]<B_COV: return f"三个月覆盖率{pct6(s['cov'])}，残余缺口{s['tres']}件分布在{s['resmo']}个月"
    return f"合计覆盖率{pct6(s['cov'])}，但单月销量峰值形成{s['tres']}件残余缺口"
def risk_action(s):
    if s["sku"]=="SKU-12": return "无采购渠道：优先扩排自有产能并锁定外协增量，必要时调整需求承诺"
    if s["cov"]<B_COV: return "采购触顶后仍缺口：按周跟踪到货，协调外协增产并评估需求降级"
    return "缺口集中在单月：提前锁定采购到货节奏并保留外协应急产能"
for i,s in enumerate(RES_SKUS):
    r=5+i; sr=4+s["si"]
    vals=[(f"='{NKJ}'!A{sr}",s["sku"]),(f"='{NKJ}'!B{sr}",s["name"]),(f"='{NKJ}'!N{sr}",s["grade"]),
          (f"='{NKJ}'!G{sr}",s["td"]),(f"='{NKJ}'!L{sr}",s["ts"]),(f"='{NKJ}'!M{sr}",float(s["cov"])),
          (f"='{NKJ}'!O{sr}",s["tres"]),(f"='{NKJ}'!R{sr}",s["resmo"]),(f"='{NKJ}'!S{sr}","产能受限" if s["cov"]<B_COV else "月度缺口"),
          risk_cause(s),risk_action(s)]
    fmts={4:INT,5:INT,6:PCT6,7:INT,8:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,13,1,"自有产能池核查",bold=True); ws.merge_cells("A13:J13")
for j,h in enumerate(["期间","自有申领合计","需求侧自有产能需求","产能池上限","申领利用率","需求利用率","产能池判定","超配量","风险级别","处置建议"],1): put(ws,14,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTH_AGGS):
    r=15+i
    pool_status="超配风险" if m["is_over"] else ("紧平衡" if m["util"]>=D("0.95") else "正常")
    risk_level="高" if m["is_over"] else ("中" if m["util"]>=D("0.95") else "低")
    advice=("申领量超出产能池，按SKU优先级裁剪并启动扩产评估" if m["is_over"] else
            "产能池接近满负荷，保留应急外协并限制插单" if risk_level=="中" else "产能池可覆盖申领，维持滚动监控")
    vals=[m["month"],
      (f"=SUMIFS('{NK}'!$E$4:$E$39,'{NK}'!$C$4:$C$39,$A{r})",m["so"]),
      (f"=SUMIFS('{NK}'!$Q$4:$Q$39,'{NK}'!$C$4:$C$39,$A{r})",m["snh"]),
      (f"=VLOOKUP($A{r},'{NKP}'!$A$60:$B$62,2,FALSE)",m["pool"]),
      (f"=IF(D{r}=0,0,B{r}/D{r})",float(m["util"])),
      (f"=IF(D{r}=0,0,C{r}/D{r})",float(m["nh_util"])),
      (f'=IF(B{r}>D{r},"超配风险",IF(E{r}>=0.95,"紧平衡","正常"))',pool_status),
      (f"=MAX(0,B{r}-D{r})",m["over"]),
      (f'=IF(G{r}="超配风险","高",IF(G{r}="紧平衡","中","低"))',risk_level),advice]
    fmts={2:INT,3:INT,4:INT,5:PCT6,6:PCT6,8:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,19,1,"MOQ冗余超配单元格",bold=True); ws.merge_cells("A19:H19")
for j,h in enumerate(["SKU编码","品名","期间","产能层缺口","采购计划量","MOQ冗余","采购金额（元）","处置建议"],1): put(ws,20,j,h,bold=True,fill=HDR)
for i,c in enumerate(EXC_CELLS):
    r=21+i; sr=CELL_SRC_ROW[c["key"]]
    vals=[(f"='{NK}'!A{sr}",c["sku"]),(f"='{NK}'!B{sr}",c["name"]),(f"='{NK}'!C{sr}",c["month"]),
          (f"='{NK}'!K{sr}",c["gap"]),(f"='{NK}'!H{sr}",c["plan"]),(f"='{NK}'!P{sr}",c["exc"]),
          (f"='{NK}'!S{sr}",f2(c["amt"])),"评估拆单、跨月合并或延后尾数采购，避免MOQ冗余转为库存超配"]
    fmts={4:INT,5:INT,6:INT,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,36,1,"风险闭合校验",bold=True); ws.merge_cells("A36:F36")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,37,j,h,bold=True,fill=HDR)
rchecks=[
 ("产能受限SKU数","=COUNTA(A5:A11)",len(RES_SKUS),f'=COUNTIF(\'{NKJ}\'!$S$4:$S$15,"产能受限")+COUNTIF(\'{NKJ}\'!$S$4:$S$15,"月度缺口")',len(RES_SKUS),INT,"持续性+月度缺口"),
 ("自有产能池超配月数",'=COUNTIF(G15:G17,"超配风险")',sum(1 for m in MONTH_AGGS if m["is_over"]),f'=COUNTIF(\'{NKF}\'!$K$43:$K$45,"超配风险")',sum(1 for m in MONTH_AGGS if m["is_over"]),INT,"申领合计>产能池"),
 ("自有产能池超配量合计","=SUM(H15:H17)",sum(m["over"] for m in MONTH_AGGS),f"=SUM('{NKF}'!$J$43:$J$45)",sum(m["over"] for m in MONTH_AGGS),INT,"超配量闭合"),
 ("MOQ冗余单元格数","=COUNTA(A21:A33)",len(EXC_CELLS),f"=SUM('{NK}'!$U$4:$U$39)",len(EXC_CELLS),INT,"冗余>0"),
 ("MOQ冗余合计","=SUM(F21:F33)",int(TEXC),f"='{NK}'!P41",int(TEXC),INT,"冗余量闭合"),
 ("缺口月数合计","=SUM(H5:H11)",sum(s["resmo"] for s in RES_SKUS),f"='{NK}'!T41",len(GAP_CELLS),INT,"受限SKU缺口月=缺口单元格"),
]
for i,(name,lf,lv,rf,rv,fmt,note) in enumerate(rchecks,38):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,26,12,12,14,12,13,10,16,54,60]); wrap_all(ws,1); ws.freeze_panes="A5"

# 统计与核验
NST="统计与核验"
COMBO_GAP_MONTHS=sum(1 for m in MONTH_AGGS if m["cov"]<B_COV)
OVER_MONTHS=sum(1 for m in MONTH_AGGS if m["is_over"])
OVER_TOTAL=sum(m["over"] for m in MONTH_AGGS)
EXC_SKU_CNT=sum(1 for s in SKU_AGGS if s["texc"]>0)
TOTAL_COV=D(TS)/D(TD)
ws=wb.create_sheet(NST)
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["核验项","公式结果","期望值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
schecks=[
 ("SKU覆盖数",f"=COUNTA('{NKJ}'!$A$4:$A$15)",len(SKU_AGGS),INT,"12个常规SKU全覆盖"),
 ("月度核算单元格数",f"=COUNTA('{NK}'!$A$4:$A$39)",len(CELLS),INT,"12SKU×3月"),
 ("补货建议行数",f"=COUNTA('{NKC}'!$A$4:$A$33)",len(PURCH),INT,"产能层缺口>0"),
 ("补货状态闭合",f"=SUM('{NKC}'!$B$37:$B$41)",len(PURCH),INT,"五类状态合计=补货行数"),
 ("缺口单元格数",f"=SUM('{NK}'!$T$4:$T$39)",len(GAP_CELLS),INT,"残余缺口>0"),
 ("缺口清单闭合",f"=COUNTA('{NKF}'!$A$49:$A$65)",len(GAP_CELLS),INT,"缺口清单=缺口标记"),
 ("单元格分级闭合",f"=SUM('{NKF}'!$B$70:$E$70)",len(CELLS),INT,"四档合计=36"),
 ("SKU分级闭合",f"=SUM('{NKF}'!$B$71:$E$71)",len(SKU_AGGS),INT,"四档合计=12"),
 ("月度组合分级闭合",f"=SUM('{NKF}'!$B$72:$E$72)",len(MONTH_AGGS),INT,"四档合计=3"),
 ("组合缺口月数",f"=COUNTIF('{NKF}'!$L$43:$L$45,\"组合缺口月\")",COMBO_GAP_MONTHS,INT,"组合覆盖率<100%"),
 ("产能受限SKU数",f"=COUNTA('{NKR}'!$A$5:$A$11)",len(RES_SKUS),INT,"持续性受限+月度缺口"),
 ("自有产能池超配月数",f"=COUNTIF('{NKR}'!$G$15:$G$17,\"超配风险\")",OVER_MONTHS,INT,"申领合计>产能池"),
 ("自有产能池超配量合计",f"=SUM('{NKR}'!$H$15:$H$17)",OVER_TOTAL,INT,"件"),
 ("MOQ冗余单元格数",f"=SUM('{NK}'!$U$4:$U$39)",len(EXC_CELLS),INT,"冗余>0"),
 ("MOQ冗余涉及SKU数",f"=SUM('{NKJ}'!$T$4:$T$15)",EXC_SKU_CNT,INT,"SKU冗余合计>0"),
 ("需求预测合计",f"=SUM('{NK}'!$D$4:$D$39)",int(TD),INT,"件"),
 ("可供能力合计",f"=SUM('{NK}'!$L$4:$L$39)",int(TS),INT,"件"),
 ("组合覆盖率",f"=IF(SUM('{NK}'!$D$4:$D$39)=0,0,SUM('{NK}'!$L$4:$L$39)/SUM('{NK}'!$D$4:$D$39))",float(TOTAL_COV),PCT6,"可供能力÷需求预测"),
 ("采购计划合计",f"=SUM('{NK}'!$H$4:$H$39)",int(TPLAN),INT,"件"),
 ("采购金额合计",f"=SUM('{NK}'!$S$4:$S$39)",float(f2(TAMT)),NUM2,"元"),
 ("残余缺口合计",f"=SUM('{NK}'!$O$4:$O$39)",int(TRES),INT,"件"),
 ("MOQ冗余合计",f"=SUM('{NK}'!$P$4:$P$39)",int(TEXC),INT,"件"),
 ("需求勾稽差",f"=ROUND(SUM('{NK}'!$D$4:$D$39)-SUM('{NKJ}'!$G$4:$G$15),2)",0.0,NUM2,"月度核算=SKU归集"),
 ("可供能力勾稽差",f"=ROUND(SUM('{NK}'!$L$4:$L$39)-SUM('{NKJ}'!$L$4:$L$15),2)",0.0,NUM2,"月度核算=SKU归集"),
 ("采购计划勾稽差",f"=ROUND(SUM('{NK}'!$H$4:$H$39)-SUM('{NKC}'!$K$4:$K$33),2)",0.0,NUM2,"月度核算=补货建议"),
 ("采购金额勾稽差",f"=ROUND(SUM('{NK}'!$S$4:$S$39)-SUM('{NKC}'!$M$4:$M$33),2)",0.0,NUM2,"金额勾稽差必须为0"),
]
for i,(name,formula,expected,fmt,note) in enumerate(schecks,4):
    put(ws,i,1,name); put(ws,i,2,(formula,expected),fmt=fmt); put(ws,i,3,expected,fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INTG); put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,note)
notes=["勾稽要求：分项合计=合计；可供能力=确定产能上限+采购计划量逐格成立；金额勾稽差=0。",
 "精度要求：采购金额用Decimal+ROUND_HALF_UP保留2位；覆盖率与占比保留6位小数。",
 "统计对象：12个SKU×3个自然月=36个供需核算单元格；月度独立核算，不结转上月结余。",
 "场景边界：本报告是常规月度全SKU供应能力汇总，不含半年度新品铺货上限核查与春节停工影响评估。"]
for k,n in enumerate(notes,32):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[24,18,16,14,12,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# 计算底稿（公式唯一数据源快照）
ws=wb.create_sheet(NKP)
ws.cell(1,1,f"{ENTITY} · 计算底稿快照").font=TF; ws.merge_cells("A1:I1")
ws.cell(3,1,"本表保存交付物公式引用的唯一数据源：SKU主数据（行5-16）、SKU×月度核算输入与采购计划（行21-56）、自有产能池（行60-62）。源数据取自附件02/03，MOQ与上限规则取自附件05。").font=NF
ws.merge_cells("A3:I3"); ws.row_dimensions[3].height=30
for j,h in enumerate(["SKU编码","品名","品类","销售单位","采购MOQ","采购单价","渠道备注"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS):
    r=5+i; row=[s[0],s[1],s[2],s[3],s[4],s[5],CH_HINT[i]]
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=INT if j==5 else NUM2 if j==6 else None)
put(ws,18,1,"SKU×月度核算输入与采购计划快照",bold=True); ws.merge_cells("A18:I18")
ws.cell(19,1,"采购计划量已按附件05执行MOQ向上取整和采购月度上限约束；本快照用于交付物跨表复算。").font=NF
ws.merge_cells("A19:I19")
for j,h in enumerate(["期间键","SKU编码","期间","需求预测","自有产能上限","外协产能上限","采购渠道上限","采购计划量","采购单价"],1): put(ws,20,j,h,bold=True,fill=HDR)
for i,c in enumerate(CELLS):
    r=21+i; row=[c["key"],c["sku"],c["month"],c["d"],c["own"],c["out"],c["pc"],c["plan"],c["price"]]
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=INT if 4<=j<=8 else NUM2 if j==9 else None)
put(ws,58,1,"自有产能池月度上限",bold=True); ws.merge_cells("A58:C58")
for j,h in enumerate(["期间","产能池上限","口径说明"],1): put(ws,59,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTHS):
    r=60+i
    for j,v in enumerate([m,POOL[m],"全公司自有工厂月度总产能；申领合计超过产能池构成超配风险"],1): put(ws,r,j,v,fmt=INT if j==2 else None)
put(ws,64,1,"覆盖率分档界快照",bold=True); ws.merge_cells("A64:C64")
for j,h in enumerate(["分档","界值","判定规则"],1): put(ws,65,j,h,bold=True,fill=HDR)
for i,(g,b,note) in enumerate(band_defs,66):
    put(ws,i,1,g); put(ws,i,2,float(b) if b!="—" else "—",fmt=PCT6 if b!="—" else None); put(ws,i,3,note)
autowidth(ws,[18,28,14,12,14,14,14,14,12]); wrap_all(ws,1); ws.freeze_panes="A20"

# ---------- formula validation / cached OOXML readback ----------
def verify_cached_xlsx(path):
    ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path) as z:
        files={n:z.read(n) for n in z.namelist()}
    wr=ET.fromstring(files["xl/workbook.xml"])
    rel=ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets={}
    for e in rel:
        raw=e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]]=raw if raw.startswith("xl/") else "xl/"+raw
    sm={e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    formula_count=0; cached=0; errors=[]; max_error=0.0
    for sheet,fn in sm.items():
        root=ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.find(f"{{{ns}}}f") is None: continue
            coord=c.attrib.get("r"); key=(sheet,coord); formula_count+=1
            if key not in EXPECT:
                errors.append((sheet,coord,"missing-expectation")); continue
            ve=c.find(f"{{{ns}}}v")
            if ve is None or ve.text is None:
                errors.append((sheet,coord,"missing-cache")); continue
            cached+=1; exp=EXPECT[key]; got=ve.text
            if isinstance(exp,str):
                if got!=exp: errors.append((sheet,coord,exp,got))
                continue
            try:
                diff=abs(float(got)-float(exp)); max_error=max(max_error,diff)
                if diff>1e-7: errors.append((sheet,coord,exp,got,diff))
            except Exception as exc:
                errors.append((sheet,coord,exp,got,str(exc)))
    return formula_count,cached,errors,max_error

formula_semantics_max_error=validate_formula_semantics(wb)
print("formula_semantics_max_error=",formula_semantics_max_error)
out=os.path.join(DEL,"月度S&OP供应能力汇总报告.xlsx")
save_cached(wb,out)
formula_count,cached,readback_errors,readback_max_error=verify_cached_xlsx(out)
assert not readback_errors,readback_errors[:10]
assert formula_count==cached==len(EXPECT)
print("saved",out,"formulas",formula_count,"cached",cached,"readback_max_error",readback_max_error)

# ---------- spec / task / docs ----------
TODAY=date.today().isoformat()
skill_desc="销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。"
roles="供应链计划专员、S&OP计划员、需求计划分析师、采购计划专员、库存计划经理"
ability_options="汇总分SKU供应能力计划 ||| 月度滚动供需核算 ||| 覆盖率分级与缺口识别 ||| MOQ约束下补货建议 ||| 产能受限与超配风险识别"

def fmt_qty(x): return f"{int(x):,}"
def fmt_amt(x): return f"{float(x):,.2f}"
def join_ids(items): return "、".join(items)
def ordered_counts(counter,keys): return {k:counter[k] for k in keys}
def status_agg(status,field):
    rows=[c for c in PURCH if c["status"]==status]
    if field=="amt": return float(sum((c["amt"] for c in rows),D("0.00")))
    return sum(c[field] for c in rows)

prompt=f"""你是{ENTITY}供应链计划专员。{COMPANY}需要完成常规月度S&OP供应能力汇总，滚动窗口为{MONTHS[0]}、{MONTHS[1]}、{MONTHS[2]}三个自然月，输出《月度S&OP供应能力汇总报告.xlsx》，供月度S&OP例会、采购补货评审与产能协调会使用。

现提供：附件01 S&OP任务书与口径总则（滚动窗口、月度独立核算、三渠道产能、覆盖率、残余缺口、统计闭合口径）；附件02 SKU主数据与月度需求预测（12个常规SKU、采购MOQ、采购单价、3个月需求预测）；附件03 三渠道供应能力台账（自有产能/外协产能/采购渠道月度上限及自有产能池月度上限）；附件04 覆盖率分级与缺口识别规则（充裕/基本覆盖/覆盖不足/缺口四档、缺口单元格、SKU产能受限与月度组合判定）；附件05 MOQ补货与产能风险规则矩阵（采购触发、MOQ取整、月度上限、补货状态、超配风险判定）。

请完成：①按SKU×月度归集自有产能、外协产能、采购渠道三渠道产能上限，不得把上限口径混同为已承诺排产；②按月独立执行滚动供需核算，依次计算确定产能上限、产能层缺口、采购计划量、可供能力、覆盖率、残余缺口、MOQ冗余和自有产能需求，不结转上月结余；③采购计划量只在产能层缺口>0时触发，必须先按MOQ向上取整，再受采购月度上限的MOQ最大倍数约束，采购金额=采购计划量×采购单价；④按同一界值完成36个SKU×月度单元格、12个SKU三个月合计、3个月组合三层覆盖率分级，并识别残余缺口单元格与组合缺口月；⑤输出逐行补货建议，区分产能受限-残余缺口、MOQ冗余-超配、无采购渠道-需扩产/外协、采购上限不足MOQ-无法下单、正常补货五类状态；⑥识别产能受限SKU、自有产能池超配/紧平衡、MOQ冗余超配风险，并给出可执行处置建议；⑦形成单一xlsx交付物，至少包含计划汇总总览、SKU供应能力归集、月度供需核算、覆盖率分级与缺口、补货建议、产能受限与超配风险、统计与核验、计算底稿8张工作表。

注意：本题是常规月度全SKU供应能力汇总，与同波半年度新品专项区隔；不得引入新品铺货上限核查、春节停工影响评估或H1专项口径。所有数字须能由附件01~05独立复算；金额用Decimal与ROUND_HALF_UP保留2位，覆盖率、利用率和占比保留6位小数；计数必须闭合并给出勾稽校验。"""

steps=[
 "建立核算底稿：读取附件01口径、附件02 SKU主数据与月度需求、附件03三渠道产能上限和自有产能池、附件04分级规则、附件05 MOQ与风险规则，固定滚动三个月窗口和月度独立核算边界。",
 "汇总分SKU供应能力：按SKU×月度归集自有产能上限、外协产能上限和采购渠道月度上限，计算确定产能上限=自有+外协，并保留SKU级三渠道合计。",
 "执行月度滚动供需核算：逐36个SKU×月度单元格计算产能层缺口、MOQ约束采购计划量、可供能力、覆盖率、残余缺口、MOQ冗余、自有产能需求和采购金额。",
 "完成覆盖率分级与缺口识别：按充裕≥120%、基本覆盖≥100%、覆盖不足≥90%、缺口<90%的同一界值，分别判定36个单元格、12个SKU合计和3个月组合，并列示残余缺口清单。",
 "生成MOQ约束补货建议：对产能层缺口>0的单元格逐行计算MOQ取整需求、上限内最大可下单量、最终采购计划量、金额、残余缺口和补货状态，并给出动作建议。",
 "识别产能受限与超配风险：汇总SKU三个月覆盖率与缺口月数，核查自有产能池申领合计、需求侧自有产能需求、超配量和紧平衡状态，单列MOQ冗余超配单元格。",
 "输出计划汇总并闭环验证：在总览中呈现SKU覆盖、月度组合、补货、缺口、产能池、MOQ冗余和采购金额核心指标，用统计与核验表闭合行数、分级、金额和跨表勾稽。",
]

cell_grade_text="、".join(f"{g}{GC[g]}格" for g in GRADE_NAMES)
sku_grade_text="、".join(f"{g}{SGC[g]}个" for g in GRADE_NAMES)
month_grade_cnt=Counter(m["grade"] for m in MONTH_AGGS)
month_grade_text="、".join(f"{g}{month_grade_cnt[g]}个月" for g in GRADE_NAMES)
status_text="、".join(f"{s}{STATUS_CNT[s]}行" for s in status_order if STATUS_CNT[s]>0)
res_ids=join_ids(s["sku"] for s in RES_SKUS)
persistent_ids=join_ids(s["sku"] for s in PERSISTENT_SKUS)
monthly_only_ids=join_ids(s["sku"] for s in MONTHLY_ONLY_SKUS)
exc_skus=[s["sku"] for s in SKU_AGGS if s["texc"]>0]
exc_sku_text=join_ids(exc_skus)
def month_sum(month,field): return sum(c[field] for c in CELLS if c["month"]==month)
def month_amt(month): return sum((c["amt"] for c in CELLS if c["month"]==month),D("0.00"))
month_lines=[]
for m in MONTH_AGGS:
    mm=m["month"]
    month_lines.append(f"{mm}需求{fmt_qty(m['td'])}件、可供{fmt_qty(m['ts'])}件、采购{fmt_qty(month_sum(mm,'plan'))}件、覆盖率{pct6(m['cov'])}、分级{m['grade']}、残余缺口{fmt_qty(month_sum(mm,'res'))}件")
month_text="；".join(month_lines)
top_gap_text="；".join(f"{c['key']}残余{c['res']}件" for c in sorted(GAP_CELLS,key=lambda x:x["res"],reverse=True)[:5])
min_cov_sku=min(SKU_AGGS,key=lambda x:x["cov"])
max_cov_sku=max(SKU_AGGS,key=lambda x:x["cov"])

golden=f"""《月度S&OP供应能力汇总报告》目标结论
（{ENTITY} · 常规月度全SKU供应能力汇总 · 报告基准日{BASE_DATE.isoformat()}）

一、总体结论
滚动窗口{MONTHS[0]}~{MONTHS[2]}覆盖12个常规SKU、36个SKU×月度核算单元格。三个月需求预测合计{fmt_qty(TD)}件，三渠道归集后可供能力合计{fmt_qty(TS)}件，组合覆盖率{pct6(TOTAL_COV)}；MOQ约束后采购计划合计{fmt_qty(TPLAN)}件，采购金额合计{fmt_amt(TAMT)}元。采购落地后仍有残余缺口{fmt_qty(TRES)}件，同时因MOQ向上取整形成冗余供给{fmt_qty(TEXC)}件。月度组合表现为：{month_text}；其中{MONTHS[1]}为唯一组合缺口月。

二、分SKU供应能力归集
12个SKU均完成自有产能、外协产能、采购渠道三渠道上限归集。SKU三个月合计覆盖率分级为{sku_grade_text}。充裕SKU为SKU-04、SKU-07；缺口SKU为SKU-09、SKU-10、SKU-12。{min_cov_sku['sku']}无采购渠道，三个月合计覆盖率{pct6(min_cov_sku['cov'])}，是最低覆盖率SKU；{max_cov_sku['sku']}覆盖率{pct6(max_cov_sku['cov'])}，是最高覆盖率SKU。

三、月度滚动供需核算
各月独立核算、不结转上月结余。{MONTHS[0]}需求{fmt_qty(MONTH_AGGS[0]['td'])}件、可供{fmt_qty(MONTH_AGGS[0]['ts'])}件、覆盖率{pct6(MONTH_AGGS[0]['cov'])}；{MONTHS[1]}需求{fmt_qty(MONTH_AGGS[1]['td'])}件、可供{fmt_qty(MONTH_AGGS[1]['ts'])}件、覆盖率{pct6(MONTH_AGGS[1]['cov'])}，为覆盖不足；{MONTHS[2]}需求{fmt_qty(MONTH_AGGS[2]['td'])}件、可供{fmt_qty(MONTH_AGGS[2]['ts'])}件、覆盖率{pct6(MONTH_AGGS[2]['cov'])}。三个月采购量分别为{fmt_qty(month_sum(MONTHS[0],'plan'))}件、{fmt_qty(month_sum(MONTHS[1],'plan'))}件、{fmt_qty(month_sum(MONTHS[2],'plan'))}件，采购金额分别为{fmt_amt(month_amt(MONTHS[0]))}元、{fmt_amt(month_amt(MONTHS[1]))}元、{fmt_amt(month_amt(MONTHS[2]))}元。

四、覆盖率分级与缺口识别
36个SKU×月度单元格分级为{cell_grade_text}；12个SKU合计分级为{sku_grade_text}；3个月组合分级为{month_grade_text}。残余缺口>0的缺口单元格共{len(GAP_CELLS)}个，残余缺口合计{fmt_qty(TRES)}件。缺口横跨奶粉、纸尿裤、湿巾、辅食、洗护、服饰多品类，其中婴儿洗护和婴儿服饰最严重；按单格残余缺口排序，前五项为{top_gap_text}。

五、MOQ约束下补货建议
产能层缺口>0触发补货建议{len(PURCH)}行，状态分布为{status_text}。其中，产能受限-残余缺口{STATUS_CNT['产能受限-残余缺口']}行，采购{fmt_qty(status_agg('产能受限-残余缺口','plan'))}件、金额{fmt_amt(status_agg('产能受限-残余缺口','amt'))}元、残余{fmt_qty(status_agg('产能受限-残余缺口','res'))}件；MOQ冗余-超配{STATUS_CNT['MOQ冗余-超配']}行，采购{fmt_qty(status_agg('MOQ冗余-超配','plan'))}件、金额{fmt_amt(status_agg('MOQ冗余-超配','amt'))}元、冗余{fmt_qty(status_agg('MOQ冗余-超配','exc'))}件。SKU-08在{MONTHS[2]}采购上限360件低于MOQ400件，不能下单；SKU-12三个月均无采购渠道，只能通过自有扩排或外协增量处理。

六、产能受限与超配风险
产能受限或存在月度残余缺口的SKU共{len(RES_SKUS)}个：{res_ids}。其中{persistent_ids}为持续性产能受限，{monthly_only_ids}为合计覆盖但单月缺口。自有产能池{MONTHS[0]}申领{fmt_qty(MONTH_AGGS[0]['so'])}件、超配{MONTH_AGGS[0]['over']}件；{MONTHS[1]}申领{fmt_qty(MONTH_AGGS[1]['so'])}件、超配{MONTH_AGGS[1]['over']}件；{MONTHS[2]}申领{fmt_qty(MONTH_AGGS[2]['so'])}件、未超配但申领利用率{pct6(MONTH_AGGS[2]['util'])}，属于紧平衡。MOQ冗余单元格{len(EXC_CELLS)}个，涉及{EXC_SKU_CNT}个SKU（{exc_sku_text}），冗余合计{fmt_qty(TEXC)}件，应通过拆单、跨月合并或延后尾数采购降低库存超配。

七、计划汇总输出
交付物按计划汇总总览、SKU供应能力归集、月度供需核算、覆盖率分级与缺口、补货建议、产能受限与超配风险、统计与核验、计算底稿8张工作表输出。所有分项合计与总计闭合，采购金额勾稽差0.00元；覆盖率、利用率和占比均保留6位小数。建议例会优先审议SKU-12无采购渠道缺口、SKU-09/SKU-10婴儿洗护持续缺口、{MONTHS[1]}组合缺口月，以及{MONTHS[0]}和{MONTHS[1]}自有产能池超配裁剪顺序。"""

TOTAL_OWN=sum(c["own"] for c in CELLS)
TOTAL_OUT=sum(c["out"] for c in CELLS)
TOTAL_PC=sum(c["pc"] for c in CELLS)
TOTAL_CAPPC=sum(c["cappc"] for c in CELLS)

rubrics=[
 ["常规月度S&OP场景边界与核算口径正确","必须识别本题为常规月度全SKU供应能力汇总：12个常规SKU、2026-12~2027-02三个自然月、月度独立核算且不结转上月结余；不得引入H1新品铺货上限、春节停工或半年度专项口径","场景边界决定需求分母、供给归集层级和风险解释；把本题写成新品专项会使供给上限、缺口归因和建议动作全部错位","提示词场景说明、附件01任务书与滚动窗口、TASK.md场景区隔、交付物统计与核验 notes",f"SKU={len(SKU_AGGS)}个、月份={len(MONTHS)}个、单元格={len(CELLS)}个，容差±0；基准日{BASE_DATE.isoformat()}","允许调整报告版式和sheet顺序，但必须保留常规月度、全SKU、滚动三个月、月度独立核算四个要素","把任务写成H1新品专项、把三个月缺口结转累计、或将自有产能池上限当成SKU级可直接使用产能——场景与口径失败"],
 ["分SKU三渠道供应能力归集完整准确","36个SKU×月度单元格均须归集自有产能上限、外协产能上限、采购渠道月度上限；确定产能上限必须等于自有+外协，采购上限只用于后续MOQ补货，不得提前计入确定产能","三渠道角色不同：自有/外协构成确定供给能力，采购是缺口触发后的补充渠道；混淆口径会高估可供能力并压低缺口","附件03月度产能上限、附件01三渠道定义、交付物SKU供应能力归集/月度供需核算/计算底稿",f"三个月自有{fmt_qty(TOTAL_OWN)}件、外协{fmt_qty(TOTAL_OUT)}件、采购上限{fmt_qty(TOTAL_PC)}件、确定产能{fmt_qty(TOTAL_CAPPC)}件；SKU-12采购上限0件，容差±0","允许用透视表或长表展示，但每个SKU×月度必须能回溯到三渠道原始上限和期间键","把采购上限直接加进确定产能、漏掉SKU-12无采购渠道、或只给SKU合计不给月度明细——归集失败"],
 ["月度滚动供需核算逐格正确","逐格计算需求、确定产能、产能层缺口、采购计划量、可供能力、覆盖率、残余缺口、MOQ冗余、自有产能需求和采购金额；各月独立，不得用上月盈余抵本月缺口","滚动S&OP的核心是按月暴露供需矛盾；跨月结转会掩盖月度组合缺口和采购时点风险","附件01滚动窗口与核算口径、附件02需求预测、交付物月度供需核算",f"总需求{fmt_qty(TD)}件、总可供{fmt_qty(TS)}件、组合覆盖率{pct6(TOTAL_COV)}；{MONTHS[0]}={pct6(MONTH_AGGS[0]['cov'])}、{MONTHS[1]}={pct6(MONTH_AGGS[1]['cov'])}、{MONTHS[2]}={pct6(MONTH_AGGS[2]['cov'])}，比率容差±0.000001","允许增加期初库存敏感性分析作为补充，但本题判定口径不得把库存或未承诺产能纳入可供能力","用总需求总供给一次性平均、把月度盈余结转、或分母改用可供能力/产能而非需求预测——核算失败"],
 ["覆盖率三层分级与组合缺口月识别正确","必须按同一界值完成36个单元格、12个SKU三个月合计、3个月组合三层分级：充裕≥120%、基本覆盖≥100%、覆盖不足≥90%、缺口<90%；三层分布必须各自闭合","统一界值才能让单元格、SKU和月度组合可横向比较；只报单一层级会漏掉局部缺口或组合风险","附件04覆盖率分级标准、交付物覆盖率分级与缺口/计划汇总总览",f"单元格：{cell_grade_text}；SKU：{sku_grade_text}；月度组合：{month_grade_text}；组合缺口月{COMBO_GAP_MONTHS}个（{MONTHS[1]}），容差±0","允许用颜色或图表辅助表达，但四档名称、界值、分母和互斥计数不得改变","只给覆盖率不给分级、三层使用不同界值、把2027-01组合覆盖不足误判为基本覆盖或未识别组合缺口月——分级失败"],
 ["缺口单元格识别与排序完整","必须列示残余缺口>0的17个SKU×月度单元格，包含SKU、期间、需求、可供能力、覆盖率、残余缺口、原因和处置建议；残余缺口合计必须等于5,745件","缺口清单是例会决策对象，不能只给汇总覆盖率；单格排序决定产能协调优先级","附件04缺口识别规则、交付物覆盖率分级与缺口缺口清单、月度供需核算残余缺口列",f"缺口单元格{len(GAP_CELLS)}个、残余缺口{fmt_qty(TRES)}件；前五项为{top_gap_text}，容差±0","允许按SKU、月份或缺口量不同排序，但17个单元格不得遗漏且残余缺口口径必须为需求-可供能力","把产能层缺口当残余缺口、漏掉采购后仍不足的单元格、或只列SKU不列月份——缺口识别失败"],
 ["MOQ约束下补货建议计算正确","只对产能层缺口>0的30个单元格生成补货建议；每行必须先算MOQ向上取整需求，再算采购上限内MOQ最大倍数，最终采购计划量取两者最小值且为MOQ整数倍","MOQ和月度上限是采购可执行性的硬约束；只看缺口会生成不可下单数量，忽略上限会高估可供能力","附件05 MOQ补货规则、附件02 MOQ与单价、附件03采购上限、交付物补货建议/计算底稿",f"补货{len(PURCH)}行、采购计划{fmt_qty(TPLAN)}件；状态为{status_text}；SKU-08|{MONTHS[2]}上限360件<MOQ400件计划0件，容差±0","允许增加供应商或到货周维度，但不得改变MOQ倍数、上限截断和触发条件","直接按缺口量下单、只做MOQ取整不校验上限、把无采购渠道行也给采购量、或漏掉上限不足一个MOQ判例——补货算法失败"],
 ["采购金额、残余缺口与MOQ冗余勾稽正确","采购金额必须逐行等于采购计划量×采购单价并汇总；残余缺口=max(0,需求-可供能力)，MOQ冗余=max(0,采购计划量-产能层缺口)；分项合计与月度核算、SKU归集、补货建议三处一致","金额是采购评审输入，残余与冗余是风险对冲的一体两面；任何勾稽差都会破坏S&OP汇总可信度","附件01精度与勾稽、附件05统计口径、交付物补货建议/月度供需核算/统计与核验",f"采购金额{fmt_amt(TAMT)}元、残余缺口{fmt_qty(TRES)}件、MOQ冗余{fmt_qty(TEXC)}件；月度金额为{fmt_amt(month_amt(MONTHS[0]))}/{fmt_amt(month_amt(MONTHS[1]))}/{fmt_amt(month_amt(MONTHS[2]))}元，金额勾稽差0.00元","允许按品类或供应商另做金额透视，但总表、月度表、SKU表和补货建议表的口径必须一致","金额用单价×缺口而非计划量、四舍五入到整数元、百分比只保留2位、或分项合计与总计不等——勾稽失败"],
 ["产能受限SKU与自有产能池风险识别正确","必须识别三个月合计覆盖率<100%或存在月度残余缺口的7个SKU，并区分持续性产能受限与单月缺口；同时核查自有产能池申领合计是否超过月度产能池上限","SKU级受限说明结构性缺口，产能池超配说明跨SKU申领不可同时兑现；二者必须联动，否则补货建议不可执行","附件04 SKU产能受限规则、附件05产能受限与超配判定、附件03自有产能池、交付物产能受限与超配风险",f"受限SKU={res_ids}；持续性{len(PERSISTENT_SKUS)}个（{persistent_ids}）、单月缺口{len(MONTHLY_ONLY_SKUS)}个（{monthly_only_ids}）；产能池超配{OVER_MONTHS}个月、超配量{OVER_TOTAL}件，容差±0","允许增加SKU优先级或产能裁剪方案，但受限清单、缺口月数和产能池超配量不得遗漏","只按合计覆盖率识别而漏掉SKU-06单月缺口、把需求侧自有产能需求当成申领上限、或未识别2026-12/2027-01超配——风险识别失败"],
 ["计划汇总输出结构与统计闭合可审计","交付物必须是单一xlsx，包含计划汇总总览、SKU供应能力归集、月度供需核算、覆盖率分级与缺口、补货建议、产能受限与超配风险、统计与核验、计算底稿8张工作表；关键结果须由真实公式跨表联动并有缓存值","S&OP报告既要给结论也要可复算；没有计算底稿和闭合校验的汇总表无法支撑例会追责与滚动更新","交付物全部工作表、统计与核验、各表勾稽校验区、tmp/stats.json",f"工作表8张；GT验证公式{formula_count}个、OOXML缓存{cached}个、缓存回读误差0、公式语义复算最大误差{formula_semantics_max_error}；行数/分级/金额闭合差均为0；替代实现公式数可不同，但公式结果误差≤0.000001","允许调整列宽、样式和图表，但8类信息、真实公式、缓存值、底稿快照和闭合校验不得缺失","只交静态截图或纯文本、用硬编码结果替代公式、缺计算底稿、统计表不闭合或附件口径与交付物口径不一致——输出不可审计"],
 ["常规月度S&OP治理洞察与执行建议（加分项）","在准确结论之外提出至少1条数据驱动的治理建议，例如优先处理SKU-12无采购渠道缺口、为SKU-09/SKU-10婴儿洗护建立外协增量池、对2026-12和2027-01自有产能池超配执行SKU优先级裁剪，或对5个MOQ冗余SKU实施拆单/合并采购复盘","加分项考察把月度汇总转化为采购、产能和库存协同决策的能力；建议必须落到具体SKU、月份、数量或金额","交付物计划汇总总览、补货建议、产能受限与超配风险、统计与核验",f"建议须引用实算数字，如残余缺口{fmt_qty(TRES)}件、MOQ冗余{fmt_qty(TEXC)}件、采购金额{fmt_amt(TAMT)}元、产能池超配{OVER_TOTAL}件；不得只写加强管理","允许提出等价的产能扩排、需求降级、供应商上限重谈或库存吸收方案，但不得绕过MOQ/产能池硬约束","只复述总分、无具体SKU/月份/数量，或建议用未验证库存和新品专项产能覆盖本题缺口——不构成加分"],
]

assert len(rubrics)==10 and all(len(r)==7 for r in rubrics)

spec={
 "tid":TID,"s2":"销售与运营计划工作流","s3":"汇总供应能力计划","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴快消供应链计划与S&OP管理经验，主导过奶粉、纸尿裤、湿巾、辅食、洗护、孕产营养和婴儿服饰多品类月度供需平衡；熟悉分SKU供应能力归集、自有/外协/采购三渠道产能上限管理、滚动供需核算、覆盖率分级、缺口识别、MOQ约束补货、采购金额测算、自有产能池超配裁剪和S&OP例会计划输出；能够把多附件台账转化为可审计、可复算、可执行的月度供应能力汇总报告。",
 "prompt":prompt,
 "attach_list":"附件01_S&OP任务书与口径总则.xlsx；附件02_SKU主数据与月度需求预测.xlsx；附件03_三渠道供应能力台账.xlsx；附件04_覆盖率分级与缺口识别规则.xlsx；附件05_MOQ补货与产能风险规则矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为常规月度S&OP供应能力汇总不是单表求和。附件01固定滚动窗口、月度独立核算、三渠道产能角色、覆盖率和勾稽口径；附件02提供12个SKU的MOQ、采购单价和3个月需求预测；附件03提供逐SKU逐月自有/外协/采购三渠道上限以及全公司自有产能池；附件04提供四层覆盖率分级、缺口单元格、SKU产能受限和月度组合判定规则；附件05提供采购触发、MOQ取整、月度上限截断、补货状态和超配风险矩阵。缺任一附件，供需核算、补货量、缺口、风险或勾稽关系均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"月度S&OP供应能力汇总报告.xlsx（deliverables/，8个工作表：计划汇总总览/SKU供应能力归集/月度供需核算/覆盖率分级与缺口/补货建议/产能受限与超配风险/统计与核验/计算底稿，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览汇总SKU、月度组合、补货、缺口、产能池和MOQ冗余核心指标；SKU归集表桥接12个SKU三个月需求、三渠道、采购计划、覆盖率、缺口和金额；月度核算表逐36个SKU×月度单元格复算供需；覆盖率表给出36格、12个SKU和3个月组合三层分级及17个缺口单元格；补货建议表逐30行列示MOQ取整、上限截断、计划量、金额、状态和动作；风险表列示7个受限SKU、3个月自有产能池核查和13个MOQ冗余单元格；统计与核验表闭合行数、分级、金额和跨表勾稽；计算底稿保存公式唯一数据源。压缩成文本会丢失公式链、证据链和复算路径。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"供应链计划专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=(ability_options+" [5/5]").replace("|||",r"\|\|\|")
att_names=["附件01_S&OP任务书与口径总则.xlsx","附件02_SKU主数据与月度需求预测.xlsx","附件03_三渠道供应能力台账.xlsx","附件04_覆盖率分级与缺口识别规则.xlsx","附件05_MOQ补货与产能风险规则矩阵.xlsx"]
dlv_name="月度S&OP供应能力汇总报告.xlsx"
task_md=f'''---
title: 汇总供应能力计划 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 汇总供应能力计划 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 汇总供应能力计划 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby常规月度S&OP供应能力汇总。滚动窗口为{MONTHS[0]}~{MONTHS[2]}。任务链路为分SKU三渠道供应能力归集→月度滚动供需核算→覆盖率分级与缺口识别→MOQ约束补货建议→产能受限与超配风险识别→计划汇总输出。

## 与同波其他题区隔

- 本题是**常规月度全SKU供应能力汇总**：12个常规SKU、三个自然月、月度独立核算。
- 同波T2是半年度新品专项：H1新品铺货上限核查、春节停工影响评估。
- 本题不做新品铺货上限核查，不使用春节停工窗口，不把缺口跨月结转。
- 核心判例为SKU-12无采购渠道、SKU-08在{MONTHS[2]}上限不足一个MOQ、{MONTHS[1]}组合缺口月、{MONTHS[0]}和{MONTHS[1]}自有产能池超配。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串由 builder 合成。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：{len(SKU_AGGS)}个；月份：{len(MONTHS)}个；供需核算单元格：{len(CELLS)}个。
- 需求：{fmt_qty(TD)}件；可供能力：{fmt_qty(TS)}件；组合覆盖率：{pct6(TOTAL_COV)}。
- 采购计划：{fmt_qty(TPLAN)}件；采购金额：{fmt_amt(TAMT)}元；残余缺口：{fmt_qty(TRES)}件；MOQ冗余：{fmt_qty(TEXC)}件。
- 单元格分级：{cell_grade_text}；SKU分级：{sku_grade_text}；月度组合：{month_grade_text}。
- 补货建议：{len(PURCH)}行；状态：{status_text}。
- 缺口单元格：{len(GAP_CELLS)}个；产能受限SKU：{len(RES_SKUS)}个（{res_ids}）。
- 自有产能池超配：{OVER_MONTHS}个月，超配量{OVER_TOTAL}件；MOQ冗余单元格{len(EXC_CELLS)}个、涉及{EXC_SKU_CNT}个SKU。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{'、'.join(att_names)}
- `deliverables/`（1）：{dlv_name}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 汇总供应能力计划 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 汇总供应能力计划

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 汇总供应能力计划 |
| 场景 | 棉朵BloomBaby常规月度S&OP供应能力汇总：分SKU三渠道归集、月度滚动供需、覆盖率分级、MOQ补货、产能风险、计划输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：汇总分SKU供应能力计划、月度滚动供需核算、覆盖率分级与缺口识别、MOQ约束下补货建议、产能受限与超配风险识别。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 计划主体：{COMPANY}（品牌：{ENTITY}）供应链计划条线。
- 报告基准日：{BASE_DATE.isoformat()}；滚动窗口：{MONTHS[0]}、{MONTHS[1]}、{MONTHS[2]}。
- 对象：12个常规SKU×3个自然月=36个供需核算单元格；各月独立核算，不结转上月结余。
- 三渠道：自有产能上限+外协产能上限构成确定产能；采购渠道只在产能层缺口触发后按MOQ与月度上限形成计划量。
- 分级：充裕≥120%、基本覆盖≥100%、覆盖不足≥90%、缺口<90%；同一界值用于单元格、SKU合计和月度组合。
- 风险：SKU合计覆盖率<100%或存在月度残余缺口列入产能受限；自有申领合计超过产能池构成超配；MOQ冗余单列超配风险。

## 与同波 T2 的实质区隔

本题T1是常规月度全SKU汇总，关注既有SKU在三个月滚动窗口内的供给能力和缺口。T2是半年度新品专项，关注H1新品首发铺货上限和1-2月春节停工窗口。本题不引入新品铺货上限、春节停工系数或H1专项需求；T2不替代本题的常规月度独立核算。

## 关键数字（stats.json实算）

- 总量：需求{fmt_qty(TD)}件、可供{fmt_qty(TS)}件、组合覆盖率{pct6(TOTAL_COV)}、采购计划{fmt_qty(TPLAN)}件、采购金额{fmt_amt(TAMT)}元。
- 月度：{month_text}。
- 分级：单元格{cell_grade_text}；SKU{sku_grade_text}；组合{month_grade_text}。
- 补货：{len(PURCH)}行；{status_text}；无正常补货行。
- 缺口：{len(GAP_CELLS)}个单元格，残余缺口{fmt_qty(TRES)}件；前五项为{top_gap_text}。
- 风险：产能受限SKU {res_ids}；自有产能池超配{OVER_MONTHS}个月、{OVER_TOTAL}件；MOQ冗余{len(EXC_CELLS)}格、{fmt_qty(TEXC)}件，涉及{exc_sku_text}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{'、'.join(att_names)}
- deliverables/：{dlv_name}（{len(wb.sheetnames)}表）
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

# ---------- closure assertions / brand scan / stats.json ----------
assert len(att_names)==5 and all(os.path.exists(os.path.join(ATT,n)) for n in att_names)
assert len(wb.sheetnames)==8 and os.path.exists(out)
assert sum(GC.values())==len(CELLS) and sum(SGC.values())==len(SKU_AGGS) and sum(month_grade_cnt.values())==len(MONTH_AGGS)
assert sum(STATUS_CNT.values())==len(PURCH)
assert sum(c["res"] for c in GAP_CELLS)==TRES
assert sum(c["exc"] for c in EXC_CELLS)==TEXC
assert sum((c["amt"] for c in CELLS),D("0.00"))==TAMT
assert all(c["supply"]==c["cappc"]+c["plan"] for c in CELLS)
assert all(c["amt"]==money(D(c["plan"])*D(str(c["price"]))) for c in CELLS)

BANNED=["朵"+"芽","Do"+"oya","do"+"oya","乐"+"购"+"优"+"品"]
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!="__pycache__"]
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                text="\n".join(z.read(n).decode("utf-8","ignore") for n in z.namelist() if n.endswith(".xml"))
        else:
            text=open(p,encoding="utf-8",errors="ignore").read()
        for word in BANNED:
            if word in text: hits.append({"file":os.path.relpath(p,PKG),"word":word})
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

def sku_sum(s,field): return sum(c[field] for c in CELLS if c["si"]==s["si"])
RECON_DEMAND=float(D(TD)-D(sum(s["td"] for s in SKU_AGGS)))
RECON_SUPPLY=float(D(TS)-D(sum(s["ts"] for s in SKU_AGGS)))
RECON_PLAN=float(D(TPLAN)-D(sum(c["plan"] for c in PURCH)))
RECON_AMOUNT=float(TAMT-sum((c["amt"] for c in PURCH),D("0.00")))
RECON_AMOUNT_FORMULA=float(TAMT-sum((money(D(c["plan"])*D(str(c["price"]))) for c in CELLS),D("0.00")))
assert RECON_DEMAND==0.0 and RECON_SUPPLY==0.0 and RECON_PLAN==0.0 and RECON_AMOUNT==0.0 and RECON_AMOUNT_FORMULA==0.0
def month_details(m):
    mm=m["month"]
    return {"month":mm,"demand":m["td"],"supply":m["ts"],"coverage":float(m["cov"]),"grade":m["grade"],
            "purchase_plan":month_sum(mm,"plan"),"purchase_amount":float(month_amt(mm)),
            "residual_gap":month_sum(mm,"res"),"moq_excess":month_sum(mm,"exc"),
            "own_claimed":m["so"],"own_needed":m["snh"],"pool":m["pool"],"pool_over":m["over"],
            "claim_utilization":float(m["util"]),"need_utilization":float(m["nh_util"]),
            "pool_over_flag":m["is_over"]}
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"generated_date":TODAY,"report_base_date":BASE_DATE.isoformat(),
 "scenario":"常规月度S&OP供应能力汇总","months":MONTHS,"monthly_independent":True,"h1_new_product_scope":False,
 "sku_count":len(SKU_AGGS),"month_count":len(MONTHS),"cell_count":len(CELLS),
 "input_totals":{"own_capacity":TOTAL_OWN,"outsourced_capacity":TOTAL_OUT,"purchase_channel_cap":TOTAL_PC,"deterministic_capacity":TOTAL_CAPPC},
 "demand_total":int(TD),"supply_total":int(TS),"coverage_total":float(TOTAL_COV),
 "purchase_plan_total":int(TPLAN),"purchase_amount_total":float(TAMT),"residual_gap_total":int(TRES),"moq_excess_total":int(TEXC),
 "cell_grade_counts":ordered_counts(GC,GRADE_NAMES),"sku_grade_counts":ordered_counts(SGC,GRADE_NAMES),"month_grade_counts":ordered_counts(month_grade_cnt,GRADE_NAMES),
 "purchase_rows":len(PURCH),"purchase_status_counts":{s:STATUS_CNT[s] for s in status_order},
 "purchase_status_detail":{s:{"rows":STATUS_CNT[s],"plan":status_agg(s,"plan"),"amount":status_agg(s,"amt"),"residual_gap":status_agg(s,"res"),"moq_excess":status_agg(s,"exc")} for s in status_order},
 "gap_cell_count":len(GAP_CELLS),"gap_cells":[{"key":c["key"],"sku":c["sku"],"month":c["month"],"demand":c["d"],"supply":c["supply"],"coverage":float(c["cov"]),"grade":c["grade"],"residual_gap":c["res"]} for c in GAP_CELLS],
 "capacity_limited_skus":[s["sku"] for s in RES_SKUS],"persistent_capacity_limited_skus":[s["sku"] for s in PERSISTENT_SKUS],"monthly_only_gap_skus":[s["sku"] for s in MONTHLY_ONLY_SKUS],
 "moq_excess_cell_count":len(EXC_CELLS),"moq_excess_sku_count":EXC_SKU_CNT,"moq_excess_skus":exc_skus,
 "combo_gap_months":COMBO_GAP_MONTHS,"pool_over_months":OVER_MONTHS,"pool_over_total":OVER_TOTAL,
 "monthly_summary":[month_details(m) for m in MONTH_AGGS],
 "sku_summary":[{"sku":s["sku"],"name":s["name"],"category":s["cat"],"unit":s["unit"],"moq":s["moq"],"price":s["price"],
   "demand":s["td"],"supply":s["ts"],"own_capacity":sku_sum(s,"own"),"outsourced_capacity":sku_sum(s,"out"),"purchase_channel_cap":sku_sum(s,"pc"),
   "purchase_plan":s["tplan"],"purchase_amount":float(s["tamt"]),"residual_gap":s["tres"],"moq_excess":s["texc"],
   "coverage":float(s["cov"]),"grade":s["grade"],"gap_months":s["gapmo"],"residual_gap_months":s["resmo"]} for s in SKU_AGGS],
 "reconciliation_differences":{"demand_month_vs_sku":RECON_DEMAND,"supply_month_vs_sku":RECON_SUPPLY,"purchase_plan_month_vs_advice":RECON_PLAN,"purchase_amount_month_vs_advice":RECON_AMOUNT,"amount_formula":RECON_AMOUNT_FORMULA},
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp",
 "attachments":att_names,"deliverable":dlv_name,"deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":len(readback_errors),"formula_readback_max_error":readback_max_error,
 "formula_semantics_errors":0,"formula_semantics_max_error":formula_semantics_max_error,
 "brand_scan_hits":brand_hits,
}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"stats":"tmp/stats.json","spec":"tmp/spec.json","task":"TASK.md","docs":f"docs/tasks/{TID}.md","formulas":formula_count,"cached":cached,"readback_errors":len(readback_errors),"semantics_error":formula_semantics_max_error,"brand_hits":len(brand_hits)},ensure_ascii=False))
