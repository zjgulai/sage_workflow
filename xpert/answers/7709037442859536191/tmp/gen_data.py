#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037442859536191 调整商品需求预测：已确认异常SKU的预测调整执行。"""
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

TID = "7709037442859536191"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_CUR, PERIOD_PREV = "2026-12", "2026-11"
EXEC_DATE = date(2026, 12, 8)
CAP_NORMAL, CAP_COLD = 0.30, 0.45
GRADE_COEF = {"一级": 0.60, "二级": 0.40, "三级": 0.25}
TYPE_DIRECTION = {"需求突增": "上调", "需求突降": "下调", "断货错位": "上调"}
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def clampf(x, cap):
    return max(-cap, min(cap, x))
def pct6(x): return f"{float(x)*100:.6f}%"

# SKU主数据：id, 商品名称, 品类, 生命周期, 上市日期, 2026-12模型基线, 冷启动基准, 2026-11模型基线, 冷启动标记
SKU_ROWS = [
 ("S-01","柔棉纸尿裤L码","纸尿裤","成熟期",date(2023,3,15),5200,None,5100,False),
 ("S-02","金装幼儿奶粉3段","配方奶粉","成熟期",date(2022,6,1),4800,None,4700,False),
 ("S-03","PPSU奶瓶240ml","奶瓶","成长期",date(2024,1,20),2600,None,2500,False),
 ("S-04","有机米粉辅食","辅食","成熟期",date(2021,9,10),1900,None,1850,False),
 ("S-05","纯棉A类连体衣","童装","成长期",date(2024,11,5),3400,None,3300,False),
 ("S-06","婴儿湿巾80抽","纸品湿巾","成熟期",date(2020,5,18),6100,None,6000,False),
 ("S-07","婴儿浴露500ml","洗护","成熟期",date(2021,12,8),1500,None,1500,False),
 ("S-08","硅胶安抚奶嘴","奶嘴安抚","成长期",date(2023,8,22),2200,None,2100,False),
 ("S-09","轻便婴儿车Y5","婴儿车","成长期",date(2024,6,15),850,None,820,False),
 ("S-10","婴儿米粉原箱","辅食","成熟期",date(2022,3,12),2750,None,2700,False),
 ("S-11","云朵棉屁屁膏","洗护","成长期",date(2025,2,28),1750,None,1700,False),
 ("S-12","竹纤维口水巾","口水巾","成熟期",date(2021,4,6),4300,None,4300,False),
 ("S-13","液态奶3段","配方奶粉","成熟期",date(2023,11,20),3900,None,3850,False),
 ("S-14","针织爬服套装","童装","新品",date(2026,11,15),None,800,None,True),
 ("S-15","婴儿磨牙棒","辅食","新品",date(2026,12,1),None,400,None,True),
 ("S-16","恒温水壶恒温杯","杯壶","成熟期",date(2020,11,11),980,None,960,False),
 ("S-17","婴儿沐浴露旅行装","洗护","清仓期",date(2019,8,25),620,None,640,False),
 ("S-18","纸尿裤拉拉裤XL","纸尿裤","成熟期",date(2022,8,30),5600,None,5600,False),
]

# 已确认需求异常清单（T3输出，本题输入）：id, sku, 类型, 等级, 证据偏离率, 调整方向, 确认人, 确认日期, 证据摘要
ANOMALY_ROWS = [
 ("A-01","S-01","需求突增","一级",0.55,"上调","王倩",date(2026,11,26),"11月纸尿裤类目搜索指数环比+38%，L码加购率抬升，缺货预警联动销量上行"),
 ("A-02","S-02","需求突降","二级",0.45,"下调","李昂",date(2026,11,27),"竞品低价装分流明显，3段奶粉周转天数由21天升至33天"),
 ("A-03","S-03","断货错位","一级",0.40,"上调","陈默",date(2026,11,28),"PPSU奶瓶主仓断货9天，现货恢复后订单释放，真实需求高于表观销量"),
 ("A-04","S-04","需求突降","三级",0.32,"下调","王倩",date(2026,11,29),"辅食礼盒装动销走弱，证据链单一按低置信执行"),
 ("A-05","S-05","需求突增","二级",0.50,"上调","李昂",date(2026,11,30),"连体衣秋冬款种草笔记增量，店播加购转化率环比+22%"),
 ("A-06","S-06","需求突增","二级",0.55,"上调","陈默",date(2026,12,1),"湿巾80抽装复购粘性强，平台大促预售开启带动搜索抬升"),
 ("A-07","S-07","需求突降","三级",0.40,"下调","王倩",date(2026,12,1),"浴露500ml规格偏大动销疲软，替代规格分流，证据置信度中低"),
 ("A-08","S-08","需求突增","一级",0.45,"上调","李昂",date(2026,12,2),"安抚奶嘴安全类测评内容走红，婴儿用品馆搜索排名跃升"),
 ("A-09","S-09","断货错位","二级",0.50,"上调","陈默",date(2026,12,2),"Y5轻便车华东仓断货12天，现货回补后订单集中释放"),
 ("A-10","S-10","需求突降","一级",0.40,"下调","王倩",date(2026,12,3),"米粉原箱装被单袋装替代，复购间隔拉长，降级证据充分"),
 ("A-11","S-11","需求突增","三级",0.64,"上调","李昂",date(2026,12,3),"屁屁膏新渠道铺货首月动销超预期，证据仅覆盖2周按低置信"),
 ("A-12","S-12","需求突降","二级",0.35,"下调","陈默",date(2026,12,4),"口水巾竹纤维款被纯棉款分流，线下门店陈列缩减"),
 ("A-13","S-13","断货错位","一级",0.52,"上调","王倩",date(2026,12,4),"液态奶3段华南仓断货8天，节庆备货订单被延迟释放"),
 ("A-14","S-14","需求突增","一级",0.50,"上调","李昂",date(2026,12,5),"爬服套装上市首周加购高于冷启动基准，早期动销证据强"),
 ("A-15","S-15","需求突降","二级",0.90,"下调","陈默",date(2026,12,5),"磨牙棒上市首周售罄率低于预期，冷启动基准明显高估"),
]

# 上期（2026-11）已执行调整台账：sku, 上期调整率, 上期调整基数, 上期调整后预测, 执行状态, 批准人, 执行日期, 备注
PRIOR_ROWS = [
 ("S-06",0.12,6000,6720,"已执行","需求计划经理",date(2026,11,28),"11月湿巾大促备货上调，已并入11月执行预测"),
 ("S-07",0.08,1500,1620,"已执行","需求计划经理",date(2026,11,29),"浴露节庆礼盒预热上调"),
 ("S-12",-0.05,4300,4085,"已执行","需求计划专员",date(2026,11,30),"口水巾线下陈列缩减下调"),
 ("S-13",0.10,3850,4235,"已执行","需求计划经理",date(2026,12,1),"液态奶节庆备货上调"),
 ("S-18",0.15,5600,6440,"已执行","需求计划经理",date(2026,11,27),"拉拉裤XL冬季备货上调"),
]

# 人工调整申请与审批台账：req, sku, 申请调整率, 审批级别, 审批结果, 审批人, 审批日期, 申请理由
OVERRIDE_ROWS = [
 ("R-01","S-05",0.18,"经理","已通过","周婷",date(2026,12,4),"大促备货节奏前置，申请上调18%，证据与异常方向一致"),
 ("R-02","S-08",0.25,"专员","已驳回","赵一帆",date(2026,12,4),"申请上调25%超出专员审批权限且理由不足，予以驳回"),
 ("R-03","S-10",-0.15,"经理","审批中","周婷",date(2026,12,5),"米粉降档调整申请审核中，本期先按异常计算值执行"),
 ("R-04","S-11",0.50,"总监","已通过","沈立群",date(2026,12,5),"新渠道铺货特殊上调申请，总监批准但仍受幅度上限约束"),
]

SKU = {r[0]: dict(id=r[0],name=r[1],category=r[2],lifecycle=r[3],launch=r[4],
                 model_base=r[5],cold_base=r[6],model_base_prev=r[7],cold=r[8]) for r in SKU_ROWS}
ANOM = {a[1]: a for a in ANOMALY_ROWS}
PRIOR = {p[0]: p for p in PRIOR_ROWS}
OVERR = {o[1]: o for o in OVERRIDE_ROWS}
SKU_ORDER = [r[0] for r in SKU_ROWS]

# ---------- Python-side pipeline (mirrors Excel formulas) ----------
RESULTS = {}
for sid in SKU_ORDER:
    s = SKU[sid]
    cap = CAP_COLD if s["cold"] else CAP_NORMAL
    anom = ANOM.get(sid)
    prior = PRIOR.get(sid)
    ov = OVERR.get(sid)
    has_anom = anom is not None
    if has_anom:
        grade, dev, direction = anom[3], anom[4], anom[5]
        coef = GRADE_COEF[grade]
        sign = 1 if direction == "上调" else -1
        raw = sign * dev * coef
        anom_id, atype = anom[0], anom[2]
    else:
        grade, dev, direction, coef, sign, raw = "", 0, "", 0.0, 0, 0.0
        anom_id, atype = "—", ""
    override_ok = bool(has_anom and ov is not None and ov[4] == "已通过")
    base_rate = ov[2] if override_ok else raw
    curr = clampf(base_rate, cap)
    prior_rate = prior[1] if prior else 0.0
    final_rate = clampf(curr + prior_rate, cap) if has_anom else 0.0
    adj_base = s["cold_base"] if s["cold"] else s["model_base"]
    amt_dec = D(adj_base) * D(round(final_rate, 10))
    amt = int(amt_dec.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    assert amt_dec == amt_dec.to_integral_value(), (sid, amt_dec)
    fcst = adj_base + amt
    trunc = bool(has_anom and (abs(base_rate) > cap + 1e-9 or abs(curr + prior_rate) > cap + 1e-9))
    stack = bool(has_anom and prior is not None)
    mode = "未调整" if not has_anom else ("人工覆写" if override_ok else "异常计算")
    RESULTS[sid] = dict(sku=s, anom_id=anom_id, atype=atype, grade=grade, dev=dev,
                        direction=direction, coef=coef, sign=sign, raw=raw,
                        ov=ov, override_ok=override_ok, base_rate=base_rate,
                        cap=cap, curr=curr, prior_rate=prior_rate, prior=prior,
                        final_rate=final_rate, adj_base=adj_base, amt=amt, fcst=fcst,
                        trunc=trunc, stack=stack, mode=mode)

MVALUES = [RESULTS[sid] for sid in SKU_ORDER]
assert len(MVALUES) == 18 and len(ANOMALY_ROWS) == 15 and len(PRIOR_ROWS) == 5 and len(OVERRIDE_ROWS) == 4
ADJ = [m for m in MVALUES if m["anom_id"] != "—"]
UNADJ = [m for m in MVALUES if m["anom_id"] == "—"]
assert len(ADJ) == 15 and len(UNADJ) == 3
BASE_TOTAL = sum(m["adj_base"] for m in MVALUES)
AMT_TOTAL = sum(m["amt"] for m in MVALUES)
FCST_TOTAL = sum(m["fcst"] for m in MVALUES)
assert (BASE_TOTAL, AMT_TOTAL, FCST_TOTAL) == (49650, 4658, 54308)
assert all(m["fcst"] == m["adj_base"] + m["amt"] for m in MVALUES)
UP = [m for m in MVALUES if m["final_rate"] > 0]
DOWN = [m for m in MVALUES if m["final_rate"] < 0]
ZERO = [m for m in MVALUES if m["final_rate"] == 0]
assert (len(UP), len(DOWN), len(ZERO)) == (9, 6, 3)
TRUNC_SKUS = [m["sku"]["id"] for m in MVALUES if m["trunc"]]
STACK_SKUS = [m["sku"]["id"] for m in MVALUES if m["stack"]]
COLD_SKUS = [m["sku"]["id"] for m in MVALUES if m["sku"]["cold"]]
OV_APPLIED = [m["sku"]["id"] for m in MVALUES if m["override_ok"]]
OV_FALLBACK = [m["sku"]["id"] for m in MVALUES if m["ov"] is not None and not m["override_ok"]]
assert TRUNC_SKUS == ["S-01","S-06","S-11","S-13"]
assert STACK_SKUS == ["S-06","S-07","S-12","S-13"]
assert COLD_SKUS == ["S-14","S-15"]
assert OV_APPLIED == ["S-05","S-11"] and OV_FALLBACK == ["S-08","S-10"]
GRADE_CNT = Counter(a[3] for a in ANOMALY_ROWS)
TYPE_CNT = Counter(a[2] for a in ANOMALY_ROWS)
assert GRADE_CNT == {"一级":6,"二级":6,"三级":3} and TYPE_CNT == {"需求突增":6,"需求突降":6,"断货错位":3}
MODE_CNT = Counter(m["mode"] for m in MVALUES)
assert MODE_CNT == {"异常计算":13,"人工覆写":2,"未调整":3}
# 上期台账勾稽：上期调整后预测=上期基数×(1+上期调整率)取整
for p in PRIOR_ROWS:
    assert int((D(p[2]) * (1 + D(p[1]))).quantize(Decimal("1"), rounding=ROUND_HALF_UP)) == p[3], p
PRIOR_STACKED = [p[0] for p in PRIOR_ROWS if p[0] in {m["sku"]["id"] for m in MVALUES if m["stack"]}]
assert PRIOR_STACKED == ["S-06","S-07","S-12","S-13"]
PRIOR_NOT_CARRIED = [p[0] for p in PRIOR_ROWS if p[0] not in PRIOR_STACKED]
assert PRIOR_NOT_CARRIED == ["S-18"]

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
def match_criteria(value,criteria):
    if not isinstance(criteria,str): return value==criteria
    s=criteria.strip()
    for op in ('>=','<=','<>','>','<','='):
        if s.startswith(op):
            rhs=s[len(op):].strip()
            try:
                rv=float(rhs); vv=float(value)
                return {'>=':vv>=rv,'<=':vv<=rv,'<>':vv!=rv,'>':vv>rv,'<':vv<rv,'=':vv==rv}[op]
            except (TypeError,ValueError):
                sv=str(value)
                return {'>=':sv>=rhs,'<=':sv<=rhs,'<>':sv!=rhs,'>':sv>rhs,'<':sv<rhs,'=':sv==rhs}[op]
    return value==criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if match_criteria(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if match_criteria(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    return None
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
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback: fallback if value is None else value,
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
        except Exception as exc:
            raise RuntimeError(f"formula eval failed at {sheet}!{coord}: {formula}") from exc
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"调整任务书",f"{ENTITY} · 2026年12月预测调整执行任务书",["项目","内容"],[
 ["执行主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["调整期间","2026-12 滚动计划周期；上期2026-11已执行调整仅作叠加参照"],
 ["对象范围","附件02全部SKU；仅对附件03已确认需求异常清单内SKU执行调整"],
 ["输入证据","附件01本规则书、附件02 SKU基线与主数据、附件03已确认异常清单、附件04上期调整台账、附件05覆写审批台账"],
 ["输出","调整后需求预测与调整明细报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"调整规则",f"{ENTITY} · 预测调整规则",["规则","名称","执行口径"],[
 ["R1","分级调整系数","一级异常0.60、二级0.40、三级0.25"],
 ["R2","异常计算调整率","调整方向上调=+1、下调=-1；异常计算调整率=方向符号×证据偏离率×分级调整系数"],
 ["R3","幅度上限","常规SKU单期|调整率|≤30%；冷启动SKU≤45%；超限截断至上限并标记触顶"],
 ["R4","连续两期叠加","上期已执行调整且本期有确认异常时，最终调整率=clamp(单期截断后调整率+上期调整率,±上限)；无本期确认异常不调整、不延续"],
 ["R5","人工覆写审批","仅审批结果=已通过的覆写生效，覆写调整率替代异常计算调整率作为本期基础调整率，仍受幅度上限约束；已驳回/审批中不生效，回退异常计算调整率"],
 ["R6","冷启动口径","无2026-12模型基线的新品SKU以冷启动基准预测为调整基数，幅度上限45%"],
 ["R7","无异常不调整","无已确认需求异常的SKU调整率=0、调整后预测=调整基数；上期调整不自动延续到无异常期"],
],[10,22,100])
sheet_table(wb,"计算顺序",f"{ENTITY} · 调整计算顺序与勾稽要求",["步骤","口径","说明"],[
 ["1","确定本期基础调整率","已通过人工覆写→覆写调整率；否则→异常计算调整率（方向符号×证据偏离率×分级系数）"],
 ["2","单期幅度截断","按SKU类型取上限（常规30%/冷启动45%），超限截断并标记"],
 ["3","连续两期叠加","有上期已执行调整则叠加上期调整率，叠加结果再按同一上限截断"],
 ["4","调整基数","冷启动SKU用冷启动基准预测；其余用2026-12模型基线预测"],
 ["5","调整量与调整后","调整量=调整基数×最终调整率（取整到个位）；调整后预测=调整基数+调整量"],
 ["6","勾稽要求","调整后-基数-调整量逐行差=0；SKU计数、分类计数与合计全部闭合"],
],[10,22,100])
wb.save(os.path.join(ATT,"附件01_调整规则与任务书.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU预测基线",f"{ENTITY} · SKU预测基线与主数据（{PERIOD_CUR}）",["SKU编号","商品名称","品类","生命周期阶段","上市日期","冷启动标记","2026-12模型基线预测","冷启动基准预测","2026-11模型基线预测"],
 [[s["id"],s["name"],s["category"],s["lifecycle"],s["launch"],"是" if s["cold"] else "否",s["model_base"],s["cold_base"],s["model_base_prev"]] for s in (SKU[i] for i in SKU_ORDER)],
 [10,20,12,14,14,12,18,16,18],{5:"yyyy-mm-dd",7:INT,8:INT,9:INT},
 ["无2026-12模型基线的新品SKU该列留空，以冷启动基准预测为调整基数；冷启动基准列仅新品有值。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 字段口径",["字段","说明"],[
 ["生命周期阶段","成熟期/成长期/新品/清仓期；新品且无滚动模型基线者按冷启动处理"],
 ["2026-12模型基线预测","模型输出的当月需求预测，单位件；冷启动SKU无此值"],
 ["冷启动基准预测","新品上市首月预测基准，单位件；仅冷启动SKU有值"],
 ["调整基数","本题调整计算使用的基数：冷启动SKU取冷启动基准，其余取2026-12模型基线"],
],[22,104])
wb.save(os.path.join(ATT,"附件02_SKU预测基线与主数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"已确认异常清单",f"{ENTITY} · 已确认需求异常清单（T3输出，本题输入）",["异常ID","SKU编号","商品名称","异常类型","异常等级","证据偏离率","调整方向","确认人","确认日期","证据摘要"],
 [[a[0],a[1],SKU[a[1]]["name"],a[2],a[3],a[4],a[5],a[6],a[7],a[8]] for a in ANOMALY_ROWS],
 [10,10,18,12,10,12,10,10,12,72],{6:PCT6,9:"yyyy-mm-dd"},
 ["证据偏离率为异常证据显示的需求偏离幅度（绝对值）；调整方向由异常类型判定：需求突增/断货错位=上调，需求突降=下调。"])
sheet_table(wb,"异常口径",f"{ENTITY} · 异常字段口径",["字段","说明"],[
 ["异常等级","一级=高置信、二级=中置信、三级=低置信；对应调整系数0.60/0.40/0.25"],
 ["证据偏离率","证据显示的实际需求相对预测的偏离幅度，取值0~1以上，按绝对值记录"],
 ["调整方向","上调=预测应上修、下调=预测应下修；断货错位因表观销量被压低按上调处理"],
 ["确认状态","本清单全部为已确认异常；未确认异常不进入本期调整范围"],
],[18,104])
wb.save(os.path.join(ATT,"附件03_已确认需求异常清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"上期调整台账",f"{ENTITY} · 上期（{PERIOD_PREV}）已执行调整台账",["SKU编号","商品名称","上期期间","上期调整基数","上期调整率","上期调整后预测","执行状态","批准人","执行日期","备注"],
 [[p[0],SKU[p[0]]["name"],PERIOD_PREV,p[2],p[1],p[3],p[4],p[5],p[6],p[7]] for p in PRIOR_ROWS],
 [10,18,12,14,12,16,12,14,12,48],{5:PCT6,9:"yyyy-mm-dd"},
 ["上期调整率为已执行调整的实际调整率；上期调整后预测=上期调整基数×(1+上期调整率)取整。"])
sheet_table(wb,"叠加口径",f"{ENTITY} · 连续两期叠加口径",["项目","口径"],[
 ["叠加条件","SKU在上期已执行调整，且本期存在已确认需求异常"],
 ["叠加公式","最终调整率=clamp(单期截断后调整率+上期调整率,±本期幅度上限)"],
 ["不延续","本期无已确认异常的SKU不调整，上期调整率不自动带入本期"],
 ["基数口径","叠加只作用于调整率，本期调整基数仍为2026-12模型基线或冷启动基准"],
],[22,104])
wb.save(os.path.join(ATT,"附件04_上期调整执行台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"覆写审批台账",f"{ENTITY} · 人工调整申请与审批台账",["申请单号","SKU编号","商品名称","申请调整率","申请理由","审批级别","审批结果","审批人","审批日期"],
 [[o[0],o[1],SKU[o[1]]["name"],o[2],o[7],o[3],o[4],o[5],o[6]] for o in OVERRIDE_ROWS],
 [10,10,18,12,64,10,10,10,12],{4:PCT6,9:"yyyy-mm-dd"},
 ["仅审批结果=已通过的覆写申请生效；已驳回与审批中均不生效，本期回退异常计算调整率。"])
sheet_table(wb,"审批口径",f"{ENTITY} · 覆写审批口径",["项目","口径"],[
 ["生效条件","审批结果=已通过；覆写调整率替代异常计算调整率作为本期基础调整率"],
 ["上限约束","覆写调整率仍受SKU幅度上限约束（常规30%/冷启动45%），超限截断"],
 ["回退规则","已驳回、审批中或无申请的SKU，按异常计算调整率执行"],
 ["适用范围","覆写仅对本清单内已确认异常SKU的本期调整率进行替代"],
],[22,104])
wb.save(os.path.join(ATT,"附件05_人工调整申请与审批台账.xlsx"))

# ---------- snapshot ranges on 调整说明 (positions contractual) ----------
SKU_SNAP = "'调整说明'!$A$18:$I$35"
ANOM_SNAP = "'调整说明'!$A$39:$I$53"
PRIOR_SNAP = "'调整说明'!$A$57:$G$61"
OVERR_SNAP = "'调整说明'!$A$65:$H$68"
GRADE_SNAP = "'调整说明'!$A$72:$B$74"

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="调整结论总览"
ws.cell(1,1,f"{ENTITY} · 2026年12月调整后需求预测与调整明细报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"调整期间",PERIOD_CUR,None),(4,"上期参照期间",PERIOD_PREV,None),(5,"调整执行日",EXEC_DATE,"yyyy-mm-dd"),
 (6,"常规SKU单期幅度上限",CAP_NORMAL,PCT6),(7,"冷启动SKU单期幅度上限",CAP_COLD,PCT6),
 (8,"一级异常调整系数",GRADE_COEF["一级"],PCT6),(9,"二级异常调整系数",GRADE_COEF["二级"],PCT6),(10,"三级异常调整系数",GRADE_COEF["三级"],PCT6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["SKU总数",("=COUNTA('SKU调整明细'!A4:A21)",18),"附件02全部SKU"],
 ["已确认异常SKU数",('=COUNTIF(\'SKU调整明细\'!J4:J21,"<>—")',15),"附件03清单一一对应"],
 ["本期调整SKU数",('=COUNTIF(\'SKU调整明细\'!X4:X21,"<>未调整")',15),"执行调整的SKU"],
 ["未调整SKU数",('=COUNTIF(\'SKU调整明细\'!X4:X21,"未调整")',3),"无确认异常不调整"],
 ["调整基数合计（件）",("=SUM('SKU调整明细'!F4:F21)",49650),"冷启动基准+模型基线"],
 ["调整量合计（件）",("=SUM('SKU调整明细'!Y4:Y21)",4658),"基数×最终调整率取整"],
 ["调整后预测合计（件）",("=SUM('SKU调整明细'!Z4:Z21)",54308),"基数+调整量"],
 ["上调SKU数",('=COUNTIF(\'SKU调整明细\'!W4:W21,">0")',9),"最终调整率>0"],
 ["下调SKU数",('=COUNTIF(\'SKU调整明细\'!W4:W21,"<0")',6),"最终调整率<0"],
 ["触顶截断SKU数",('=COUNTIF(\'SKU调整明细\'!AA4:AA21,"是")',4),"单期或叠加触上限"],
 ["连续两期叠加SKU数",('=COUNTIF(\'SKU调整明细\'!AB4:AB21,"是")',4),"上期已执行+本期有异常"],
 ["冷启动调整SKU数",('=COUNTIF(\'SKU调整明细\'!AC4:AC21,"是")',2),"新品无模型基线"],
 ["人工覆写生效数",('=COUNTIF(\'SKU调整明细\'!X4:X21,"人工覆写")',2),"审批已通过"],
 ["异常计算调整数",('=COUNTIF(\'SKU调整明细\'!X4:X21,"异常计算")',13),"按异常证据计算"],
 ["确认异常记录数",("=COUNTA('异常证据复算'!A4:A18)",15),"附件03全量"],
 ["覆写申请数",("=COUNTA('覆写审批核验'!A4:A7)",4),"附件05全量"],
 ["上期调整记录数",("=COUNTA('上期调整桥接'!A4:A8)",5),"附件04全量"],
 ["逐行桥接差合计",("=SUM('SKU调整明细'!AD4:AD21)",0),"调整后-基数-调整量"],
]
fmts={5:INT,6:INT,7:INT}
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=fmts.get(i) if j==2 else None)
autowidth(ws,[24,14,56]); wrap_all(ws,1)

# SKU adjustment detail sheet (pipeline)
ws=wb.create_sheet("SKU调整明细")
headers=["SKU编号","商品名称","品类","生命周期阶段","冷启动标记","调整基数","2026-12模型基线预测","冷启动基准预测","上期调整率","异常ID","证据偏离率","异常等级","调整方向","分级调整系数","方向符号","异常计算调整率","覆写单号","覆写调整率","覆写审批结果","本期基础调整率","单期幅度上限","单期截断后调整率","最终调整率","调整方式","调整量","调整后预测","是否触顶截断","是否连续两期叠加","是否冷启动","勾稽差"]
ws.cell(1,1,f"{ENTITY} · 18个SKU预测调整明细管线").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,4):
    r=row; sid=m["sku"]["id"]
    vals=[sid,
      (f'=IFERROR(VLOOKUP($A{r},{SKU_SNAP},2,FALSE),"")',m["sku"]["name"]),
      (f'=IFERROR(VLOOKUP($A{r},{SKU_SNAP},3,FALSE),"")',m["sku"]["category"]),
      (f'=IFERROR(VLOOKUP($A{r},{SKU_SNAP},4,FALSE),"")',m["sku"]["lifecycle"]),
      (f'=IFERROR(VLOOKUP($A{r},{SKU_SNAP},6,FALSE),"否")',"是" if m["sku"]["cold"] else "否"),
      (f'=IF(E{r}="是",IFERROR(VLOOKUP($A{r},{SKU_SNAP},8,FALSE),0),IFERROR(VLOOKUP($A{r},{SKU_SNAP},7,FALSE),0))',m["adj_base"]),
      (f'=IF(E{r}="是","无基线",IFERROR(VLOOKUP($A{r},{SKU_SNAP},7,FALSE),""))',"无基线" if m["sku"]["cold"] else m["sku"]["model_base"]),
      (f'=IF(E{r}="是",IFERROR(VLOOKUP($A{r},{SKU_SNAP},8,FALSE),0),"—")',m["sku"]["cold_base"] if m["sku"]["cold"] else "—"),
      (f'=IFERROR(VLOOKUP($A{r},{PRIOR_SNAP},2,FALSE),0)',m["prior_rate"]),
      (f'=IFERROR(VLOOKUP($A{r},{ANOM_SNAP},2,FALSE),"—")',m["anom_id"]),
      (f'=IFERROR(VLOOKUP($A{r},{ANOM_SNAP},5,FALSE),0)',m["dev"]),
      (f'=IFERROR(VLOOKUP($A{r},{ANOM_SNAP},4,FALSE),"")',m["grade"]),
      (f'=IFERROR(VLOOKUP($A{r},{ANOM_SNAP},6,FALSE),"")',m["direction"]),
      (f'=IFERROR(VLOOKUP(L{r},{GRADE_SNAP},2,FALSE),0)',m["coef"]),
      (f'=IF(M{r}="上调",1,IF(M{r}="下调",-1,0))',m["sign"]),
      (f'=O{r}*K{r}*N{r}',m["raw"]),
      (f'=IFERROR(VLOOKUP($A{r},{OVERR_SNAP},2,FALSE),"")',m["ov"][0] if m["ov"] else ""),
      (f'=IFERROR(VLOOKUP($A{r},{OVERR_SNAP},3,FALSE),0)',m["ov"][2] if m["ov"] else 0),
      (f'=IFERROR(VLOOKUP($A{r},{OVERR_SNAP},5,FALSE),"")',m["ov"][4] if m["ov"] else ""),
      (f'=IF(AND(J{r}<>"—",S{r}="已通过"),R{r},IF(J{r}<>"—",P{r},0))',m["base_rate"]),
      (f'=IF(E{r}="是",{CAP_COLD},{CAP_NORMAL})',m["cap"]),
      (f'=MAX(-U{r},MIN(U{r},T{r}))',m["curr"]),
      (f'=IF(J{r}<>"—",MAX(-U{r},MIN(U{r},V{r}+I{r})),0)',m["final_rate"]),
      (f'=IF(J{r}="—","未调整",IF(S{r}="已通过","人工覆写","异常计算"))',m["mode"]),
      (f'=ROUND(F{r}*W{r},0)',m["amt"]),
      (f'=F{r}+Y{r}',m["fcst"]),
      (f'=IF(J{r}="—","否",IF(OR(ABS(T{r})>U{r}+0.000001,ABS(V{r}+I{r})>U{r}+0.000001),"是","否"))',"是" if m["trunc"] else "否"),
      (f'=IF(AND(J{r}<>"—",I{r}<>0),"是","否")',"是" if m["stack"] else "否"),
      (f'=E{r}',"是" if m["sku"]["cold"] else "否"),
      (f'=Z{r}-F{r}-Y{r}',0)]
    fmts={6:INT,7:INT,8:INT,11:PCT6,14:PCT6,15:INT,16:PCT6,18:PCT6,20:PCT6,21:PCT6,22:PCT6,23:PCT6,25:INT,26:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,23,1,"管线说明",bold=True); ws.merge_cells("A23:AD23")
ws.cell(24,1,"本期基础调整率=T：已通过人工覆写取覆写率，否则取异常计算率(P=方向符号×偏离率×系数)；V=单期截断；W=叠加上期调整率后再截断；无确认异常(J=—)时W=0不调整。",).font=NF
ws.merge_cells("A24:AD24")
autowidth(ws,[10,18,10,12,10,10,16,14,10,9,10,9,9,10,8,11,9,10,10,11,10,11,10,10,9,11,11,11,9,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# Anomaly evidence recalculation sheet
ws=wb.create_sheet("异常证据复算")
eh=["异常ID","SKU编号","商品名称","异常类型","异常等级","证据偏离率","调整方向","分级调整系数","方向符号","异常计算调整率","单期幅度上限","单期截断后调整率","是否触顶","确认人","确认日期","证据摘要"]
ws.cell(1,1,f"{ENTITY} · 15条已确认异常证据级复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,a in enumerate(ANOMALY_ROWS,4):
    r=row; m=RESULTS[a[1]]
    vals=[a[0],a[1],
      (f'=IFERROR(VLOOKUP(B{r},{SKU_SNAP},2,FALSE),"")',SKU[a[1]]["name"]),
      a[2],a[3],a[4],a[5],
      (f'=IFERROR(VLOOKUP(E{r},{GRADE_SNAP},2,FALSE),0)',m["coef"]),
      (f'=IF(G{r}="上调",1,-1)',m["sign"]),
      (f'=I{r}*F{r}*H{r}',m["raw"]),
      (f'=IF(IFERROR(VLOOKUP(B{r},{SKU_SNAP},6,FALSE),"否")="是",{CAP_COLD},{CAP_NORMAL})',m["cap"]),
      (f'=MAX(-K{r},MIN(K{r},J{r}))',max(-m["cap"],min(m["cap"],m["raw"]))),
      (f'=IF(ABS(J{r})>K{r}+0.000001,"是","否")',"是" if abs(m["raw"])>m["cap"]+1e-9 else "否"),
      a[6],a[7],a[8]]
    fmts={6:PCT6,8:PCT6,9:INT,10:PCT6,11:PCT6,12:PCT6}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j) if j!=15 else "yyyy-mm-dd")
put(ws,20,1,"复算闭合",bold=True); ws.merge_cells("A20:P20")
put(ws,21,1,"异常记录数",bold=True); put(ws,21,2,("=COUNTA(A4:A18)",15),fmt=INT)
put(ws,21,3,"与SKU调整明细异常关联数一致",bold=True); put(ws,21,4,('=COUNTIF(\'SKU调整明细\'!J4:J21,"<>—")',15),fmt=INT)
put(ws,21,5,"差异",bold=True); put(ws,21,6,("=B21-D21",0),fmt=INT)
put(ws,21,7,( '=IF(F21=0,"通过","失败")',"通过"))
put(ws,22,1,"注：本表为异常证据级单期计算；人工覆写生效的SKU（S-05、S-11）在SKU调整明细中以覆写率替代本表计算值。",).font=NF
ws.merge_cells("A22:P22")
autowidth(ws,[9,9,16,10,9,10,9,10,8,11,10,11,9,9,11,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# Override approval verification sheet
ws=wb.create_sheet("覆写审批核验")
oh=["申请单号","SKU编号","商品名称","申请调整率","审批级别","审批结果","审批人","审批日期","申请理由","本期基础调整率","处理结论"]
ws.cell(1,1,f"{ENTITY} · 人工调整申请与审批核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(oh))
for j,h in enumerate(oh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,o in enumerate(OVERRIDE_ROWS,4):
    r=row; m=RESULTS[o[1]]
    vals=[o[0],o[1],
      (f'=IFERROR(VLOOKUP(B{r},{SKU_SNAP},2,FALSE),"")',SKU[o[1]]["name"]),
      o[2],o[3],o[4],o[5],o[6],o[7],
      (f'=IFERROR(VLOOKUP(B{r},\'SKU调整明细\'!$A$4:$T$21,20,FALSE),0)',m["base_rate"]),
      (f'=IF(F{r}="已通过","覆写生效，替代异常计算调整率",IF(F{r}="已驳回","驳回不生效，回退异常计算调整率","审批中本期不生效，回退异常计算调整率"))',
       "覆写生效，替代异常计算调整率" if o[4]=="已通过" else ("驳回不生效，回退异常计算调整率" if o[4]=="已驳回" else "审批中本期不生效，回退异常计算调整率"))]
    fmts={4:PCT6,8:"yyyy-mm-dd",10:PCT6}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,9,1,"审批闭合",bold=True); ws.merge_cells("A9:K9")
put(ws,10,1,"申请总数",bold=True); put(ws,10,2,("=COUNTA(A4:A7)",4),fmt=INT)
put(ws,10,3,"已通过",bold=True); put(ws,10,4,('=COUNTIF(F4:F7,"已通过")',2),fmt=INT)
put(ws,10,5,"已驳回",bold=True); put(ws,10,6,('=COUNTIF(F4:F7,"已驳回")',1),fmt=INT)
put(ws,10,7,"审批中",bold=True); put(ws,10,8,('=COUNTIF(F4:F7,"审批中")',1),fmt=INT)
put(ws,10,9,"差异",bold=True); put(ws,10,10,("=B10-D10-F10-H10",0),fmt=INT)
put(ws,10,11,( '=IF(J10=0,"通过","失败")',"通过"))
autowidth(ws,[9,9,16,11,9,9,9,11,56,13,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# Prior-period adjustment bridge sheet
ws=wb.create_sheet("上期调整桥接")
ph=["SKU编号","商品名称","上期期间","上期调整基数","上期调整率","上期调整后预测","执行状态","批准人","执行日期","本期是否叠加","本期最终调整率","叠加说明"]
ws.cell(1,1,f"{ENTITY} · 上期调整执行与本期叠加桥接").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PRIOR_ROWS,4):
    r=row; m=RESULTS[p[0]]
    vals=[p[0],
      (f'=IFERROR(VLOOKUP(A{r},{SKU_SNAP},2,FALSE),"")',SKU[p[0]]["name"]),
      PERIOD_PREV,p[2],p[1],
      (f'=ROUND(D{r}*(1+E{r}),0)',p[3]),
      p[4],p[5],p[6],
      (f'=IFERROR(VLOOKUP(A{r},\'SKU调整明细\'!$A$4:$AB$21,28,FALSE),"否")',"是" if m["stack"] else "否"),
      (f'=IFERROR(VLOOKUP(A{r},\'SKU调整明细\'!$A$4:$W$21,23,FALSE),0)',m["final_rate"]),
      (f'=IF(J{r}="是","本期有确认异常，叠加上期调整率后再按上限截断","本期无确认异常，上期调整不延续")',
       "本期有确认异常，叠加上期调整率后再按上限截断" if m["stack"] else "本期无确认异常，上期调整不延续")]
    fmts={4:INT,5:PCT6,6:INT,9:"yyyy-mm-dd",11:PCT6}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,10,1,"桥接闭合",bold=True); ws.merge_cells("A10:L10")
put(ws,11,1,"上期记录数",bold=True); put(ws,11,2,("=COUNTA(A4:A8)",5),fmt=INT)
put(ws,11,3,"本期叠加",bold=True); put(ws,11,4,('=COUNTIF(J4:J8,"是")',4),fmt=INT)
put(ws,11,5,"不延续",bold=True); put(ws,11,6,('=COUNTIF(J4:J8,"否")',1),fmt=INT)
put(ws,11,7,"差异",bold=True); put(ws,11,8,("=B11-D11-F11",0),fmt=INT)
put(ws,11,9,( '=IF(H11=0,"通过","失败")',"通过"))
put(ws,12,1,"注：S-18上期已执行+15%但本期无确认异常，本期不调整、不延续；其余4条上期记录均与本期异常SKU叠加。",).font=NF
ws.merge_cells("A12:L12")
autowidth(ws,[9,16,10,12,10,13,10,12,11,11,11,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# Reconciliation sheet
ws=wb.create_sheet("勾稽校验")
ws.cell(1,1,f"{ENTITY} · 调整执行勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("SKU总数闭合","=COUNTA('SKU调整明细'!A4:A21)",18,"附件02全部SKU"),
 ("调整基数合计（件）","=SUM('SKU调整明细'!F4:F21)",49650,"冷启动基准+模型基线"),
 ("调整量合计（件）","=SUM('SKU调整明细'!Y4:Y21)",4658,"基数×最终调整率取整"),
 ("调整后预测合计（件）","=SUM('SKU调整明细'!Z4:Z21)",54308,"基数+调整量"),
 ("逐行桥接差合计","=SUM('SKU调整明细'!AD4:AD21)",0,"调整后-基数-调整量"),
 ("逐行桥接差非零计数",'=COUNTIF(\'SKU调整明细\'!AD4:AD21,"<>0")',0,"任一行差≠0即失败"),
 ("调整方向分布闭合",'=COUNTIF(\'SKU调整明细\'!W4:W21,">0")+COUNTIF(\'SKU调整明细\'!W4:W21,"<0")+COUNTIF(\'SKU调整明细\'!W4:W21,"=0")',18,"上调+下调+未调整=18"),
 ("上调SKU数",'=COUNTIF(\'SKU调整明细\'!W4:W21,">0")',9,"最终调整率>0"),
 ("下调SKU数",'=COUNTIF(\'SKU调整明细\'!W4:W21,"<0")',6,"最终调整率<0"),
 ("未调整SKU数",'=COUNTIF(\'SKU调整明细\'!W4:W21,"=0")',3,"无确认异常"),
 ("触顶截断SKU数",'=COUNTIF(\'SKU调整明细\'!AA4:AA21,"是")',4,"单期或叠加触上限"),
 ("连续两期叠加SKU数",'=COUNTIF(\'SKU调整明细\'!AB4:AB21,"是")',4,"上期已执行+本期有异常"),
 ("冷启动调整SKU数",'=COUNTIF(\'SKU调整明细\'!AC4:AC21,"是")',2,"新品无模型基线"),
 ("人工覆写生效数",'=COUNTIF(\'SKU调整明细\'!X4:X21,"人工覆写")',2,"审批已通过"),
 ("异常计算调整数",'=COUNTIF(\'SKU调整明细\'!X4:X21,"异常计算")',13,"按异常证据计算"),
 ("确认异常记录数","=COUNTA('异常证据复算'!A4:A18)",15,"附件03全量"),
 ("覆写申请闭合","=COUNTA('覆写审批核验'!A4:A7)",4,"2生效+2回退"),
 ("上期调整闭合","=COUNTA('上期调整桥接'!A4:A8)",5,"4叠加+1不延续"),
]
for row,(name,lf,rv,note) in enumerate(checks,4):
    put(ws,row,1,name)
    put(ws,row,2,(lf,rv),fmt=INT); put(ws,row,3,rv,fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT)
    put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
    put(ws,row,6,note)
autowidth(ws,[24,16,16,14,10,52]); wrap_all(ws,1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("调整说明")
ws.cell(1,1,f"{ENTITY} · 调整说明与源数据快照").font=TF; ws.merge_cells("A1:V1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("优先级","人工覆写审批→幅度上限→分级系数→异常计算；无确认异常不调整"),
 ("调整期间","2026-12滚动计划周期；上期2026-11已执行调整仅作叠加参照，不改变本期基数"),
 ("分级调整系数","一级0.60、二级0.40、三级0.25；异常计算调整率=方向符号×证据偏离率×系数"),
 ("幅度上限","常规SKU单期|调整率|≤30%；冷启动SKU≤45%；超限截断并标记触顶"),
 ("连续两期叠加","有上期已执行调整且本期有确认异常时，最终调整率=clamp(单期截断后+上期调整率,±上限)；无本期异常不延续"),
 ("人工覆写","仅审批结果=已通过生效，覆写率替代异常计算率作本期基础调整率，仍受幅度上限；已驳回/审批中回退异常计算"),
 ("冷启动","无2026-12模型基线的新品以冷启动基准预测为调整基数，上限45%"),
 ("无异常不调整","无已确认需求异常SKU调整率=0、调整后=基线；上期调整不自动延续"),
 ("计算顺序","①本期基础调整率→②单期截断→③叠加上期调整率→④叠加截断→⑤调整量=基数×率取整→⑥调整后=基数+调整量"),
 ("勾稽","调整后-基数-调整量逐行=0；计数与合计闭合；调整率/系数/偏离率按0.000000%百分比口径"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(16,1,"SKU主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A16:V16")
snap_headers=["SKU编号","商品名称","品类","生命周期阶段","上市日期","冷启动标记","2026-12模型基线预测","冷启动基准预测","2026-11模型基线预测"]
for j,h in enumerate(snap_headers,1): put(ws,17,j,h,bold=True,fill=HDR)
for row,s in enumerate((SKU[i] for i in SKU_ORDER),18):
    vals=[s["id"],s["name"],s["category"],s["lifecycle"],s["launch"],"是" if s["cold"] else "否",s["model_base"],s["cold_base"],s["model_base_prev"]]
    fmts={5:"yyyy-mm-dd",7:INT,8:INT,9:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(37,1,"已确认需求异常台账快照（附件03按SKU索引）").font=TF; ws.merge_cells("A37:V37")
asnap_headers=["SKU编号","异常ID","异常类型","异常等级","证据偏离率","调整方向","确认人","确认日期","证据摘要"]
for j,h in enumerate(asnap_headers,1): put(ws,38,j,h,bold=True,fill=HDR)
for row,a in enumerate(sorted(ANOMALY_ROWS,key=lambda x:x[1]),39):
    vals=[a[1],a[0],a[2],a[3],a[4],a[5],a[6],a[7],a[8]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else "yyyy-mm-dd" if j==8 else None)
ws.cell(55,1,"上期调整执行台账快照（附件04只读镜像）").font=TF; ws.merge_cells("A55:V55")
psnap_headers=["SKU编号","上期调整率","上期调整后预测","上期调整基数","执行状态","批准人","备注"]
for j,h in enumerate(psnap_headers,1): put(ws,56,j,h,bold=True,fill=HDR)
for row,p in enumerate(PRIOR_ROWS,57):
    vals=[p[0],p[1],p[3],p[2],p[4],p[5],p[7]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==2 else INT if j in (3,4) else None)
ws.cell(63,1,"人工调整申请与审批台账快照（附件05按SKU索引）").font=TF; ws.merge_cells("A63:V63")
osnap_headers=["SKU编号","申请单号","申请调整率","审批级别","审批结果","审批人","审批日期","申请理由"]
for j,h in enumerate(osnap_headers,1): put(ws,64,j,h,bold=True,fill=HDR)
for row,o in enumerate(sorted(OVERRIDE_ROWS,key=lambda x:x[1]),65):
    vals=[o[1],o[0],o[2],o[3],o[4],o[5],o[6],o[7]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else "yyyy-mm-dd" if j==7 else None)
ws.cell(70,1,"分级调整系数表").font=TF; ws.merge_cells("A70:V70")
for j,h in enumerate(["异常等级","调整系数"],1): put(ws,71,j,h,bold=True,fill=HDR)
for row,(g,c) in enumerate(GRADE_COEF.items(),72):
    put(ws,row,1,g); put(ws,row,2,c,fmt=PCT6)
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14,16,16,16,16,16,16,16,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="调整后需求预测与调整明细报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if got is None and isinstance(exp,str): got=""
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final decisions from read-back evidence fields.
detail=wv["SKU调整明细"]
for idx,m in enumerate(MVALUES,4):
    j=detail.cell(idx,10).value; t=detail.cell(idx,20).value; u=detail.cell(idx,21).value
    v=detail.cell(idx,22).value; i_rate=detail.cell(idx,9).value; w=detail.cell(idx,23).value
    f_base=detail.cell(idx,6).value; y=detail.cell(idx,25).value; z=detail.cell(idx,26).value
    has_anom = j != "—"
    exp_w = 0.0 if not has_anom else max(-u,min(u,v+i_rate))
    assert abs(w-exp_w) < 1e-7,(idx,w,exp_w)
    assert z == f_base + y,(idx,z,f_base,y)
    assert detail.cell(idx,30).value == 0,(idx,detail.cell(idx,30).value)
assert sum(wv["勾稽校验"].cell(r,4).value for r in range(4,22)) == 0
assert all(wv["勾稽校验"].cell(r,5).value == "通过" for r in range(4,22))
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
ids_by_mode={k:"、".join(m["sku"]["id"] for m in MVALUES if m["mode"]==k) for k in ("异常计算","人工覆写","未调整")}
CLOSURE_DIFFS={
 "sku_count":len(MVALUES)-18,
 "adjusted_count":len(ADJ)-15,
 "unadjusted_count":len(UNADJ)-3,
 "direction_closure":len(UP)+len(DOWN)+len(ZERO)-len(MVALUES),
 "base_fcst_bridge":BASE_TOTAL+AMT_TOTAL-FCST_TOTAL,
 "per_row_bridge":sum(abs(m["fcst"]-m["adj_base"]-m["amt"]) for m in MVALUES),
 "trunc_count":len(TRUNC_SKUS)-4,
 "stack_count":len(STACK_SKUS)-4,
 "cold_count":len(COLD_SKUS)-2,
 "override_split":len(OV_APPLIED)+len(OV_FALLBACK)-len(OVERRIDE_ROWS),
 "prior_split":len(PRIOR_STACKED)+len(PRIOR_NOT_CARRIED)-len(PRIOR_ROWS),
 "grade_closure":sum(GRADE_CNT.values())-len(ANOMALY_ROWS),
 "type_closure":sum(TYPE_CNT.values())-len(ANOMALY_ROWS),
 "mode_closure":sum(MODE_CNT.values())-len(MVALUES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "sku_total":len(MVALUES),"anomaly_total":len(ANOMALY_ROWS),"prior_total":len(PRIOR_ROWS),"override_total":len(OVERRIDE_ROWS),
 "adjusted_sku_count":len(ADJ),"unadjusted_sku_count":len(UNADJ),
 "rate_up_count":len(UP),"rate_down_count":len(DOWN),"rate_zero_count":len(ZERO),
 "trunc_sku_ids":TRUNC_SKUS,"stack_sku_ids":STACK_SKUS,"cold_sku_ids":COLD_SKUS,
 "override_applied_ids":OV_APPLIED,"override_fallback_ids":OV_FALLBACK,
 "prior_stacked_ids":PRIOR_STACKED,"prior_not_carried_ids":PRIOR_NOT_CARRIED,
 "grade_counts":dict(GRADE_CNT),"type_counts":dict(TYPE_CNT),"mode_counts":dict(MODE_CNT),
 "base_total":BASE_TOTAL,"amount_total":AMT_TOTAL,"forecast_total":FCST_TOTAL,
 "cap_normal":CAP_NORMAL,"cap_cold":CAP_COLD,"grade_coef":GRADE_COEF,
}
TODAY=date.today().isoformat()

skill_desc="需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。"
roles="需求计划师、供应计划师、商品计划师、销售与运营计划经理、库存计划师、首席供应链官、需求预测分析师、S&OP计划经理"
ability_options="调整商品需求预测 ||| 识别商品需求异常 ||| 构建商品需求预测 ||| 清洗商品销量历史 ||| 记录需求调整依据"

prompt=f"""你是{ENTITY}需求计划师。2026年12月滚动计划周期的预测调整执行：T3异常扫描已输出15条已确认需求异常，本任务对附件02中18个SKU执行预测调整，输出《调整后需求预测与调整明细报告.xlsx》，供12月滚动计划冻结、补货建议与异常复盘使用。

现提供：附件01调整规则与任务书（分级调整系数、幅度上限、连续两期叠加、人工覆写审批、冷启动口径与计算顺序）；附件02 SKU预测基线与主数据（18个SKU的品类、生命周期、2026-12模型基线预测与冷启动基准预测）；附件03已确认需求异常清单（15条，含异常类型、等级、证据偏离率、调整方向）；附件04上期调整执行台账（2026-11已执行调整5条）；附件05人工调整申请与审批台账（4份覆写申请）。

请完成：①按调整规则逐SKU计算本期基础调整率：审批结果=已通过的人工覆写以覆写调整率替代，否则按方向符号×证据偏离率×分级调整系数（一级0.60/二级0.40/三级0.25）计算；已驳回与审批中申请不生效、回退异常计算值；②按幅度上限截断：常规SKU单期|调整率|≤30%、冷启动SKU≤45%，触顶截断须标记；③对上期已执行调整且本期有确认异常的SKU做连续两期叠加：最终调整率=clamp(单期截断后调整率+上期调整率,±上限)，无本期确认异常的SKU不调整、上期调整不延续；④冷启动SKU以冷启动基准预测为调整基数；⑤计算调整量=调整基数×最终调整率（取整到个位）、调整后预测=调整基数+调整量，逐行桥接差为0；⑥输出调整结论总览、SKU调整明细、异常证据复算、覆写审批核验、上期调整桥接与勾稽校验，完成计数、分类与合计闭合。

注意：本题输入已是确认异常清单，只做调整执行与数值计算，不做异常识别扫描（与同波T3题区隔）；不重建基线预测模型，不做库存约束求解。调整率、系数与偏离率按0.000000%百分比口径，调整量与预测量取整到个位；所有数字须可由附件01~05独立复算。"""

golden=f"""《调整后需求预测与调整明细报告》目标结论
（{ENTITY} · 2026年12月滚动计划周期 · 调整执行时点2026-12-08）

一、总体结论
18个SKU中15个存在已确认需求异常并执行调整，3个无确认异常不调整。调整基数合计49650件，调整量合计+4658件，调整后预测合计54308件；上调9个SKU、下调6个SKU、未调整3个SKU。逐行桥接差（调整后-基数-调整量）合计0，18行全部闭合。

二、调整规则执行
分级调整系数为一级0.60、二级0.40、三级0.25；异常计算调整率=方向符号×证据偏离率×系数。幅度上限为常规SKU±30%、冷启动SKU±45%；计算顺序为本期基础调整率→单期截断→叠加上期调整率→叠加截断→调整量取整→调整后预测。调整方式分布为异常计算13个、人工覆写2个、未调整3个。

三、触顶截断判例
4个SKU触发幅度上限截断：S-01异常计算+33%截断至+30%（调整后6760件）；S-06叠加后+34%截断至+30%（7930件）；S-11人工覆写+50%经总监批准仍截断至+30%（2275件）；S-13单期+31.2%先截断至+30%再叠加上期+10%后+40%再截断至+30%（5070件）。

四、连续两期叠加判例
S-06上期+12%叠加本期+22%→+30%；S-07上期+8%叠加本期-10%→-2%（调整后1470件）；S-12上期-5%叠加本期-14%→-19%（3483件）；S-13如上。S-18上期已执行+15%但本期无确认异常，不调整、不延续，调整后=基线5600件。

五、人工覆写审批判例
R-01（S-05）经理批准+18%生效，替代异常计算+20%，调整后4012件；R-04（S-11）总监批准+50%生效但截断至+30%；R-02（S-08）专员申请+25%被驳回，回退异常计算+27%（2794件）；R-03（S-10）经理申请-15%审批中，本期回退异常计算-24%（2090件）。

六、冷启动判例
S-14针织爬服套装无2026-12模型基线，以冷启动基准800件为基数，上调+30%至1040件；S-15婴儿磨牙棒冷启动基准400件，下调-36%至256件——-36%超出常规30%上限但在冷启动45%上限内，不截断。

七、交付要求
交付物须保留18个SKU逐行的调整基数、上期调整率、异常ID、偏离率、分级系数、各级调整率、调整方式、调整量、调整后预测与勾稽差；校验表须闭合18个SKU、15条异常、4份覆写、5条上期记录、4个触顶、4个叠加、2个冷启动，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-12为调整期间、2026-11为上期参照；SKU范围=附件02全部18个，调整对象=附件03已确认异常SKU；规则优先级与计算顺序以附件01为准。",
 "复算异常调整率：按SKU关联已确认异常，取证据偏离率×分级调整系数（一级0.60/二级0.40/三级0.25）并按调整方向赋号，得到异常计算调整率。",
 "判定覆写与截断：审批结果=已通过的覆写以覆写率替代异常计算率，已驳回/审批中回退；本期基础调整率按单期幅度上限（常规30%/冷启动45%）截断并标记触顶。",
 "执行连续两期叠加与冷启动：对有上期已执行调整且本期有异常的SKU叠加上期调整率并再截断；无本期异常SKU不调整；冷启动SKU以冷启动基准为调整基数。",
 "计算调整量与调整后预测：调整量=调整基数×最终调整率取整到个位，调整后=基数+调整量，逐行校验桥接差为0。",
 "编制报告与闭合：输出总览、SKU明细、异常复算、覆写核验、上期桥接与勾稽校验；复核18个SKU、15条异常、4份覆写、5条上期记录及全部合计勾稽差为0。",
]

rubrics=[
 ["调整范围与输入口径正确","18个SKU全量纳入，15个已确认异常SKU执行调整、3个无异常SKU不调整；不做异常识别、不重建基线预测","输入已是确认异常清单，本题只做调整执行与数值计算，与T3异常识别扫描区隔","附件02/03、交付物SKU调整明细/调整结论总览","调整SKU15、未调整3、合计18，容差±0","允许调整列顺序与分组方式，但SKU覆盖、异常关联与不调整判定必须可追溯","对无异常SKU也套用上期调整或调整率、或重新识别异常——范围错误"],
 ["分级调整系数与异常计算正确","异常计算调整率=方向符号×证据偏离率×分级调整系数（一级0.60/二级0.40/三级0.25）；15条异常全部复算，断货错位按上调","系数分级反映证据置信度，低置信异常取较小系数避免过度调整","附件01规则、附件03异常清单、交付物异常证据复算","如S-01=+33.000000%、S-02=-18.000000%、S-04=-8.000000%、S-11计算值+16.000000%，容差±0.000001","允许先取绝对值再赋号，但方向符号与系数不得改变","漏乘系数、方向符号错误或把断货错位当下调——计算错误"],
 ["幅度上限截断正确","单期幅度上限常规±30%、冷启动±45%，超限截断并标记触顶","幅度上限是硬约束，人工覆写审批不能突破上限","附件01规则、交付物SKU调整明细/勾稽校验","触顶SKU=4：S-01(+33%→+30%)、S-06(叠加+34%→+30%)、S-11(覆写+50%→+30%)、S-13(叠加+40%→+30%)，容差±0.000001","允许用MIN/MAX或IF表达截断，但截断值与触顶标记必须一致","让覆写+50%直接生效或漏标触顶——上限失效"],
 ["连续两期叠加口径正确","有上期已执行调整且本期有确认异常时，最终调整率=clamp(单期截断后+上期调整率,±上限)；S-18上期+15%不延续","上期调整率只作叠加项，不改变本期调整基数；无本期异常不延续","附件04上期台账、交付物上期调整桥接/SKU调整明细","叠加SKU=4：S-06→+30%、S-07→-2%、S-12→-19%、S-13→+30%；不延续=1，容差±0.000001","允许复合计息表述，但须与算术叠加结果一致并可复算","忽略上期调整率、对S-18错误延续+15%、或叠加后不再截断——叠加错误"],
 ["人工覆写审批判定正确","仅审批结果=已通过的覆写生效并替代异常计算率；已驳回/审批中回退异常计算","覆写是审批结论驱动的替代路径，审批状态决定是否生效","附件05审批台账、交付物覆写审批核验/SKU调整明细","覆写申请4、生效2（S-05+18%、S-11+50%→截断+30%）、回退2（S-08+27%、S-10-24%），容差±0","允许把审批级别作为辅助说明，但生效与否只看审批结果","把已驳回/审批中申请当生效，或让覆写绕过幅度上限——审批判定错误"],
 ["冷启动调整判例正确","无2026-12模型基线的新品以冷启动基准预测为调整基数，幅度上限45%","新品无滚动基线，冷启动基准替代模型基线且上限放宽","附件02主数据、附件01规则、交付物SKU调整明细","冷启动SKU=2：S-14基准800件+30%→1040件、S-15基准400件-36%→256件；S-15未按30%截断，容差±0.000001","允许冷启动基准来源标注不同，但基数与上限口径不得改变","把冷启动SKU基线当0、套用30%上限截断S-15、或拒绝调整——冷启动错误"],
 ["调整后预测与桥接勾稽正确","调整量=调整基数×最终调整率（取整到个位），调整后=基数+调整量，逐行桥接差=0","桥接勾稽保证调整可审计、可回溯到基线","交付物SKU调整明细/勾稽校验","调整基数合计49650件、调整量合计+4658件、调整后合计54308件，逐行差合计0，容差±0件","允许调整量四舍五入到个位，但须保持基数+调整量=调整后","调整后≠基线+调整量、合计不闭合或预测量带小数——勾稽失败"],
 ["统计闭合与精度正确","计数与合计全闭合：18=15+3；上调9+下调6+未调整3=18；4覆写=2生效+2回退；5上期=4叠加+1不延续；15异常分级6/6/3","审计底稿必须可复算，闭合差与精度直接影响计划可信度","附件03/04/05、交付物勾稽校验/调整说明","各项计数容差±0；调整率/系数/偏离率0.000000%百分比口径","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、计数不闭合、类别重叠——统计错误"],
 ["交付物完整性与可追溯（加分项）","交付物含总览、SKU明细、异常复算、覆写核验、上期桥接、勾稽校验、说明7表，每SKU可从异常→系数→截断→叠加→覆写追溯","加分项考察把调整底稿转化为预测治理和S&OP决策的能力","交付物全部工作表","结构完整性判定：7表齐全、每SKU保留基数/上期率/异常ID/偏离率/系数/各级调整率/调整方式/调整量/调整后/勾稽差","允许合并部分校验页，但证据链字段不得缺失","只给调整后预测数、无规则轨迹或缺勾稽——不可审计"],
 ["预测治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如S-15冷启动首周售罄率低于预期建议复核冷启动基准方法、4个触顶SKU集中在纸尿裤/奶粉建议关注大促备货节奏、S-18上期+15%未延续建议建立调整到期复核机制","加分项考察把调整底稿转化为滚动计划治理决策的能力","交付物调整结论总览/SKU调整明细","建议必须引用具体SKU、条数、调整率或预测量，不得为空泛表述","允许其他等价洞察，如按触顶分布优化审批阈值或分级系数","只复述结论、无数据支撑，或建议绕过幅度上限——不构成加分"],
]

spec={
 "tid":TID,"s2":"需求预测工作流","s3":"调整商品需求预测","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴零售需求计划与预测经验，主导滚动S&OP预测与异常调整；熟悉需求异常确认分级、分级调整系数、幅度上限截断、连续两期调整叠加、人工覆写审批与新品冷启动预测；能够把已确认异常清单转化为可审计、可复算、可审批的调整后需求预测明细。",
 "prompt":prompt,
 "attach_list":"附件01_调整规则与任务书.xlsx；附件02_SKU预测基线与主数据.xlsx；附件03_已确认需求异常清单.xlsx；附件04_上期调整执行台账.xlsx；附件05_人工调整申请与审批台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为预测调整不是单表计算。附件01固化分级系数、幅度上限、叠加与覆写口径及计算顺序；附件02提供18个SKU的生命周期与基线/冷启动基准；附件03提供15条已确认异常的偏离率与方向；附件04提供5条上期已执行调整；附件05提供4份覆写申请与审批状态。缺任一附件，系数计算、触顶截断、叠加、覆写回退或冷启动判例均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"调整后需求预测与调整明细报告.xlsx（deliverables/，7个工作表：调整结论总览/SKU调整明细/异常证据复算/覆写审批核验/上期调整桥接/勾稽校验/调整说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出期间、阈值、结论与合计；SKU调整明细保留18行全管线（基数→系数→截断→叠加→覆写→调整量→调整后→勾稽差）；异常复算保留15条证据级计算；覆写核验核对4份申请生效/回退；上期桥接核对5条记录叠加与不延续；勾稽校验闭合全部计数与合计；说明表保存规则快照与源数据镜像。该底稿是12月滚动计划冻结与补货建议的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"需求计划师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="调整商品需求预测 \\|\\|\\| 识别商品需求异常 \\|\\|\\| 构建商品需求预测 \\|\\|\\| 清洗商品销量历史 \\|\\|\\| 记录需求调整依据 [5/5]"
task_md=f'''---
title: 调整商品需求预测 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调整商品需求预测 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 调整商品需求预测 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年12月滚动计划周期的预测调整执行。T3异常扫描已输出15条已确认需求异常，本题对18个SKU执行调整：按分级调整系数（0.60/0.40/0.25）×证据偏离率×方向符号计算异常调整率，人工覆写审批通过者替代，幅度上限常规30%/冷启动45%截断，连续两期调整叠加后再截断，输出调整后预测与调整明细。

## 与同波其他题区隔

- 本题只做**预测调整执行与数值计算**：输入已是确认异常清单，不做异常识别扫描（与T3「识别商品需求异常」区隔——T3看检测规则，本题看调整幅度约束）。
- 核心规则是分级调整系数、幅度上限截断、连续两期叠加、人工覆写审批与冷启动基数，不是异常检测阈值。
- 不重建基线预测模型、不做库存约束求解、不生成补货建议单。
- 场景锚点是异常确认后的调整执行期，不是滚动计划启动、异常扫描或误差评估。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：18个；已确认异常15条；调整15个、未调整3个；上调9、下调6。
- 合计：调整基数{BASE_TOTAL}件、调整量{AMT_TOTAL}件、调整后预测{FCST_TOTAL}件，逐行桥接差0。
- 触顶截断：{len(TRUNC_SKUS)}个（{ "、".join(TRUNC_SKUS) }）；连续两期叠加：{len(STACK_SKUS)}个（{ "、".join(STACK_SKUS) }）；冷启动：{len(COLD_SKUS)}个（{ "、".join(COLD_SKUS) }）。
- 覆写：申请{len(OVERRIDE_ROWS)}份，生效{len(OV_APPLIED)}份（{ "、".join(OV_APPLIED) }）、回退{len(OV_FALLBACK)}份（{ "、".join(OV_FALLBACK) }）。
- 上期调整：{len(PRIOR_ROWS)}条，叠加{len(PRIOR_STACKED)}条、不延续{len(PRIOR_NOT_CARRIED)}条（S-18）。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_调整规则与任务书.xlsx、附件02_SKU预测基线与主数据.xlsx、附件03_已确认需求异常清单.xlsx、附件04_上期调整执行台账.xlsx、附件05_人工调整申请与审批台账.xlsx
- `deliverables/`（1）：调整后需求预测与调整明细报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 调整商品需求预测 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调整商品需求预测

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 调整商品需求预测 |
| 场景 | 异常确认后预测值调整执行：18个SKU、15条已确认异常、分级系数/幅度上限/连续两期叠加/人工覆写/冷启动 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：调整商品需求预测、识别商品需求异常、构建商品需求预测、清洗商品销量历史、记录需求调整依据。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 期间：2026-12调整期、2026-11上期参照；执行时点2026-12-08。
- 对象：18个SKU（附件02），其中15个有已确认异常（附件03）、5个有上期已执行调整（附件04）、4个有覆写申请（附件05）。
- 规则：异常计算率=方向符号×证据偏离率×分级系数（0.60/0.40/0.25）；幅度上限常规±30%、冷启动±45%；覆写仅已通过生效且仍受上限；连续两期叠加再截断；无异常不调整、不延续。
- 判例：触顶截断4个（S-01/S-06/S-11/S-13）、叠加4个（S-06/S-07/S-12/S-13）、冷启动2个（S-14/S-15）、覆写生效2回退2、上期不延续1（S-18）。

## 与同波题目的实质区隔

本题是「调整商品需求预测」P1题（组四meta）。与T3「识别商品需求异常」因果衔接但场景独立：T3=异常识别扫描（检测规则、分级阈值），本题输入已是确认异常清单，只做调整执行与数值计算（调整幅度约束、叠加、覆写、冷启动）。与T1/T2「记录需求调整依据」不同：本题不做依据记录编制，做预测值计算与桥接。与T5「清洗商品销量历史」、T6/T7「评估需求预测误差」不同：本题不清洗数据、不评估误差。

## 关键数字（stats.json实算）

- 规模：SKU{stats_core["sku_total"]}、异常{stats_core["anomaly_total"]}、上期{stats_core["prior_total"]}、覆写{stats_core["override_total"]}。
- 调整：执行{stats_core["adjusted_sku_count"]}、未调整{stats_core["unadjusted_sku_count"]}；上调{stats_core["rate_up_count"]}、下调{stats_core["rate_down_count"]}、零{stats_core["rate_zero_count"]}。
- 合计：基数{BASE_TOTAL}件、调整量{AMT_TOTAL}件、调整后{FCST_TOTAL}件；闭合差{CLOSURE_DIFFS["base_fcst_bridge"]}。
- 判例：触顶{TRUNC_SKUS}、叠加{STACK_SKUS}、冷启动{COLD_SKUS}、覆写生效{OV_APPLIED}/回退{OV_FALLBACK}、上期叠加{PRIOR_STACKED}/不延续{PRIOR_NOT_CARRIED}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_调整规则与任务书.xlsx、附件02_SKU预测基线与主数据.xlsx、附件03_已确认需求异常清单.xlsx、附件04_上期调整执行台账.xlsx、附件05_人工调整申请与审批台账.xlsx
- deliverables/：调整后需求预测与调整明细报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"period_current":PERIOD_CUR,"period_previous":PERIOD_PREV,"exec_date":EXEC_DATE.isoformat(),
 "cap_normal":CAP_NORMAL,"cap_cold":CAP_COLD,"grade_coef":GRADE_COEF,
 "sku_summary":{m["sku"]["id"]:dict(name=m["sku"]["name"],category=m["sku"]["category"],lifecycle=m["sku"]["lifecycle"],cold=m["sku"]["cold"],adj_base=m["adj_base"],prior_rate=m["prior_rate"],anom_id=m["anom_id"],dev=m["dev"],grade=m["grade"],direction=m["direction"],coef=m["coef"],raw=m["raw"],override_ok=m["override_ok"],base_rate=m["base_rate"],cap=m["cap"],curr=m["curr"],final_rate=m["final_rate"],mode=m["mode"],amt=m["amt"],fcst=m["fcst"],trunc=m["trunc"],stack=m["stack"]) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"forecast_rounding":"取整到个位","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","adjusted":stats["adjusted_sku_count"],"base_total":BASE_TOTAL,"amount_total":AMT_TOTAL,"forecast_total":FCST_TOTAL,"trunc":TRUNC_SKUS,"stack":STACK_SKUS},ensure_ascii=False))
