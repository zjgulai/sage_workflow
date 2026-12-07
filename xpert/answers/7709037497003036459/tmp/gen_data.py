#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037497003036459 新品上市销售价格发布（棉朵BloomBaby 12个新品×4渠道）。"""
import json, math, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037497003036459"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
S2, S3, INDUSTRY = "零售定价管理工作流", "发布商品销售价格", "零售电商"
SKILL_DESC = "零售定价管理工作流是“商品与品类经营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“成本、竞争或需求发生变化”启动，编排原子Skill并交付“形成并执行合规价格方案”。"
ROLES = "首席商品官、商品总监、品类经理、类目运营经理、品牌商品经理、买手、选品经理、商品企划经理、商品计划师、定价总监、定价经理、促销规划经理"
ABILITY_OPTIONS = "测算商品目标毛利 ||| 制定商品定价方案 ||| 核验商品价格规则 ||| 发布商品销售价格"
ABILITY_PICK = [0, 1, 2, 3]
LAUNCH_AT = datetime(2026, 11, 16, 10, 0)
REPORT_AT = datetime(2026, 11, 16, 12, 0)
STD_VAR_RATE = 0.135             # 标准综合变动率：扣点+支付+营销分摊的公司标准口径
DEV_LIMIT = 0.05                 # 渠道价相对上市标准价允许偏差
COEFF_TOL = 0.025                # 授权渠道系数容差（含价格点取整影响）
PRICE_STEP = 1.0                 # 价格点按1元步进取整后减0.1元
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xl_ceiling(value, significance=1.0):
    return math.ceil(float(value) / float(significance)) * float(significance)
def money2(x): return xl_round(x, 2)
def xserial(x): return float(to_excel(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def money_s(x): return f"{float(x):,.2f}"
def dt_s(x): return x.strftime("%Y-%m-%d %H:%M")

# sku, 商品, 品类, 生产成本, 包材成本, 入库物流, 质检成本, 竞品报价1/2/3, 毛利红线, 定位系数, 规格排序
PRODUCT_ROWS = [
 ("BB-N001","云柔纸尿裤NB52","纸尿裤",24.80,2.20,1.30,0.45,59.9,64.9,69.9,0.36,1.00,1),
 ("BB-N002","云柔纸尿裤S58","纸尿裤",26.40,2.25,1.35,0.48,64.9,69.9,74.9,0.36,1.01,2),
 ("BB-N003","舒薄拉拉裤L36","拉拉裤",28.60,2.30,1.42,0.52,69.9,75.9,79.9,0.37,1.00,1),
 ("BB-N004","舒薄拉拉裤XL32","拉拉裤",30.20,2.35,1.48,0.55,74.9,79.9,84.9,0.37,1.01,2),
 ("BB-N005","柔润婴儿湿巾80抽×3包","湿巾",11.80,1.40,0.72,0.28,29.9,32.9,35.9,0.34,0.98,1),
 ("BB-N006","柔润婴儿湿巾20抽×10包","湿巾",9.60,1.25,0.65,0.24,24.9,27.9,29.9,0.34,1.00,2),
 ("BB-N007","氨基酸婴儿洗发沐浴露300ml","洗护",13.40,2.10,0.82,0.36,39.9,45.9,49.9,0.38,0.98,1),
 ("BB-N008","婴童润肤乳200ml","洗护",15.20,2.20,0.88,0.40,45.9,49.9,54.9,0.38,1.00,2),
 ("BB-N009","云感棉柔巾100抽×6包","棉柔巾",14.70,1.55,0.78,0.30,39.9,42.9,45.9,0.35,1.01,1),
 ("BB-N010","婴儿酵素洗衣液1.2L","洗涤",12.90,1.80,0.85,0.32,35.9,39.9,42.9,0.33,1.00,1),
 ("BB-N011","婴儿洗衣皂120g×4块","洗涤",7.80,1.10,0.52,0.20,21.9,24.9,26.9,0.33,1.01,2),
 ("BB-N012","隔尿垫护理垫60×90cm20片","护理垫",16.30,1.65,0.92,0.38,42.9,45.9,49.9,0.34,1.00,1),
]
# 品类价盘：下限/上限为新品上市日常销售价边界，不是促销价边界
CATEGORY_BANDS = {
 "纸尿裤": (59.9, 79.9), "拉拉裤": (69.9, 89.9), "湿巾": (19.9, 39.9),
 "洗护": (39.9, 59.9), "棉柔巾": (35.9, 49.9), "洗涤": (19.9, 45.9), "护理垫": (39.9, 59.9),
}
# 渠道：扣点率、支付费率、营销分摊率、授权价系数、生效前置小时、发布方式
CHANNEL_ROWS = [
 ("天猫旗舰店",0.055,0.006,0.070,1.00,24,"商家后台批量模板"),
 ("京东自营店",0.080,0.004,0.060,1.00,48,"供应商协同平台"),
 ("抖音旗舰店",0.050,0.006,0.085,0.98,12,"电商罗盘商品后台"),
 ("小红书旗舰店",0.045,0.006,0.075,1.02,24,"商家管理平台"),
]
CHANNELS = {r[0]: dict(commission=r[1], payment=r[2], marketing=r[3], coeff=r[4], lead_hours=r[5], mode=r[6]) for r in CHANNEL_ROWS}

# ---------- 数据计算（全部作为后续 spec/stats 的唯一事实源） ----------
PRODUCTS = []
for row in PRODUCT_ROWS:
    sku,name,cat,mfg,pack,logi,qc,c1,c2,c3,floor,pos_coef,rank = row
    cost = xl_round(mfg + pack + logi + qc, 2)
    bench = xl_round((c1 + c2 + c3) / 3.0, 2)
    cost_floor = cost / max(1.0 - floor - STD_VAR_RATE, 0.01)
    pos_target = bench * pos_coef
    std_price = xl_ceiling(max(cost_floor, pos_target), PRICE_STEP) - 0.1
    target_amt = xl_round(std_price * (1.0 - STD_VAR_RATE) - cost, 2)
    target_rate = target_amt / max(std_price, 1.0)
    band_low, band_high = CATEGORY_BANDS[cat]
    p = dict(sku=sku,name=name,category=cat,mfg=mfg,pack=pack,logi=logi,qc=qc,
             comp=[c1,c2,c3],cost=cost,benchmark=bench,cost_floor=cost_floor,
             pos_coef=pos_coef,pos_target=pos_target,std_price=std_price,
             target_amt=target_amt,target_rate=target_rate,margin_floor=floor,
             margin_buffer=target_rate-floor,band_low=band_low,band_high=band_high,rank=rank,
             calc_pass=(target_rate >= floor and std_price >= cost_floor and band_low <= std_price <= band_high))
    PRODUCTS.append(p)

PRICE_CELLS = []
for pi,p in enumerate(PRODUCTS):
    for ci,ch in enumerate(CHANNELS):
        c = CHANNELS[ch]
        var_rate = c["commission"] + c["payment"] + c["marketing"]
        price = xl_ceiling(p["std_price"] * c["coeff"], PRICE_STEP) - 0.1
        margin_amt = xl_round(price * (1.0 - var_rate) - p["cost"], 2)
        margin_rate = margin_amt / max(price, 1.0)
        min_price = p["cost"] / max(1.0 - p["margin_floor"] - var_rate, 0.01)
        deviation = price / max(p["std_price"], 1.0) - 1.0
        actual_coeff = price / max(p["std_price"], 1.0)
        point_pass = int(xl_round(price * 10.0, 0)) % 10 == 9
        cell = dict(key=f'{p["sku"]}|{ch}',sku=p["sku"],name=p["name"],category=p["category"],channel=ch,
                    std_price=p["std_price"],coeff=c["coeff"],price=price,var_rate=var_rate,cost=p["cost"],
                    margin_amt=margin_amt,margin_rate=margin_rate,margin_floor=p["margin_floor"],min_price=min_price,
                    margin_pass=price >= min_price,deviation=deviation,dev_pass=abs(deviation) <= DEV_LIMIT,
                    band_low=p["band_low"],band_high=p["band_high"],band_pass=p["band_low"] <= p["std_price"] <= p["band_high"],
                    point_pass=point_pass,actual_coeff=actual_coeff,coeff_pass=abs(actual_coeff-c["coeff"]) <= COEFF_TOL,
                    pi=pi,ci=ci)
        cell["rule_pass"] = all([cell["margin_pass"],cell["dev_pass"],cell["band_pass"],cell["point_pass"],cell["coeff_pass"]])
        PRICE_CELLS.append(cell)

ABNORMAL = {
 "BB-N005|天猫旗舰店": ("首发生效价不一致", 29.9, datetime(2026,11,15,6,30), datetime(2026,11,15,2,20)),
 "BB-N010|京东自营店": ("首发漏发", None, datetime(2026,11,14,6,20), datetime(2026,11,14,2,10)),
 "BB-N002|抖音旗舰店": ("首发生效超时", 69.9, datetime(2026,11,15,18,40), datetime(2026,11,15,15,20)),
}
PUBS = []
for cell in PRICE_CELLS:
    chinfo = CHANNELS[cell["channel"]]
    cutoff = LAUNCH_AT - timedelta(hours=chinfo["lead_hours"])
    normal_eff = cutoff - timedelta(hours=2 + ((cell["pi"] + 2 * cell["ci"]) % 5))
    submit = normal_eff - timedelta(hours=3 + ((cell["pi"] + cell["ci"]) % 4))
    initial_price, initial_eff, final_price = cell["price"], normal_eff, cell["price"]
    final_eff, first_result, exc_type = normal_eff, "正常", "无"
    if cell["key"] in ABNORMAL:
        exc_type, initial_price, final_eff, submit = ABNORMAL[cell["key"]]
        first_result = "异常"
        if exc_type == "首发生效超时": initial_eff = LAUNCH_AT + timedelta(minutes=30)
        elif exc_type == "首发漏发": initial_eff = None
        else: initial_eff = normal_eff
    PUBS.append(dict(key=cell["key"],sku=cell["sku"],channel=cell["channel"],batch=f'PB-{(cell["pi"]%3)+1}',
                     submit_at=submit,first_result=first_result,initial_price=initial_price,initial_eff=initial_eff,
                     final_price=final_price,final_eff=final_eff,final_status="已生效",
                     operator=["赵琳","周航","陈曦","吴桐"][(cell["pi"]+cell["ci"])%4],exception_type=exc_type,
                     cutoff=cutoff,approved_price=cell["price"],price_match=(final_price==cell["price"]),on_time=(final_eff<=cutoff)))

# 汇总与闭合断言
CNT_RULE = Counter("通过" if c["rule_pass"] else "退回" for c in PRICE_CELLS)
CNT_FIRST = Counter(p["first_result"] for p in PUBS)
CNT_FINAL = Counter("发布完成" if (p["price_match"] and p["on_time"] and p["final_status"] == "已生效") else "发布异常" for p in PUBS)
TARGET_RATES = [p["target_rate"] for p in PRODUCTS]
CHANNEL_MRATES = [c["margin_rate"] for c in PRICE_CELLS]
GRAND_TARGET_AMT = xl_round(sum(p["target_amt"] for p in PRODUCTS), 2)
GRAND_CHANNEL_MARGIN = xl_round(sum(c["margin_amt"] for c in PRICE_CELLS), 2)
GRAND_STD_PRICE = xl_round(sum(p["std_price"] for p in PRODUCTS), 2)
GRAND_COST = xl_round(sum(p["cost"] for p in PRODUCTS), 2)
BY_CHANNEL = {}
for ch in CHANNELS:
    rows = [c for c in PRICE_CELLS if c["channel"] == ch]
    BY_CHANNEL[ch] = dict(count=len(rows),price_sum=xl_round(sum(c["price"] for c in rows),2),
                          margin_sum=xl_round(sum(c["margin_amt"] for c in rows),2),
                          avg_margin=sum(c["margin_rate"] for c in rows)/len(rows),
                          min_margin=min(c["margin_rate"] for c in rows),max_margin=max(c["margin_rate"] for c in rows))
BY_CATEGORY = {}
for cat in CATEGORY_BANDS:
    rows = [c for c in PRICE_CELLS if c["category"] == cat]
    BY_CATEGORY[cat] = dict(count=len(rows),margin_sum=xl_round(sum(c["margin_amt"] for c in rows),2))
# Decimal分跨口径勾稽：分渠道合计、分品类合计均等于总毛利额
cm = lambda rows: sum((D(x["margin_amt"]) for x in rows), D("0.00"))
grand_margin_dec = cm(PRICE_CELLS)
channel_margin_dec = sum((cm([c for c in PRICE_CELLS if c["channel"] == ch]) for ch in CHANNELS), D("0.00"))
category_margin_dec = sum((cm([c for c in PRICE_CELLS if c["category"] == cat]) for cat in CATEGORY_BANDS), D("0.00"))
MARGIN_CROSS_DIFF = float(grand_margin_dec - channel_margin_dec) + float(grand_margin_dec - category_margin_dec)
assert len(PRODUCTS) == 12 and len(CHANNELS) == 4 and len(PRICE_CELLS) == 48 and len(PUBS) == 48
assert all(p["calc_pass"] for p in PRODUCTS)
assert CNT_RULE == {"通过": 48}
assert CNT_FIRST == {"正常": 45, "异常": 3}
assert CNT_FINAL == {"发布完成": 48}
assert all(p["price_match"] and p["on_time"] for p in PUBS)
assert grand_margin_dec == channel_margin_dec == category_margin_dec
assert MARGIN_CROSS_DIFF == 0
assert min(abs(c["deviation"])-DEV_LIMIT for c in PRICE_CELLS) < -0.002
assert max(abs(c["actual_coeff"]-c["coeff"]) for c in PRICE_CELLS) < COEFF_TOL - 0.002
print("products=12 channels=4 price_cells=48 pubs=48")
print("rule:", dict(CNT_RULE), "first:", dict(CNT_FIRST), "final:", dict(CNT_FINAL))
print("target avg=", pct6(sum(TARGET_RATES)/12), "channel margin avg=", pct6(sum(CHANNEL_MRATES)/48), "margin sum=", GRAND_CHANNEL_MARGIN)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6F, INT, INTG, DTF = '0.00', '0.000000%', '#,##0', '0.000000', 'yyyy-mm-dd hh:mm'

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
    ws = wb.create_sheet(name)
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

def verify_cached_readback(path):
    wbv = openpyxl.load_workbook(path,data_only=True,read_only=False)
    errors, max_err = [], 0.0
    for (sheet,coord),expected in EXPECT.items():
        got = wbv[sheet][coord].value
        if isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got))
        else:
            if isinstance(got,(date,datetime)): got = float(to_excel(got))
            diff = abs(float(got)-float(expected)); max_err = max(max_err,diff)
            if diff != 0: errors.append((sheet,coord,expected,got))
    assert not errors, errors[:8]
    return max_err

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
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),
         'ABS':abs,'VLOOKUP':xvlookup,'CEILING':xl_ceiling,'MOD':lambda a,b: float(a)%float(b),
         'LEN':lambda value: len(excel_text(value))}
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
        diff=abs(float(got)-float(expected))
        if diff > max_error:
            max_error=diff
        if diff > 1e-9: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"定价任务书",f"{ENTITY} · 新品上市销售价格发布任务书",["项目","内容"],[
 ["定价主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["定价对象","2026年11月新品上市波次：12个新品SKU，覆盖纸尿裤、拉拉裤、湿巾、洗护、棉柔巾、洗涤、护理垫"],
 ["渠道范围","天猫旗舰店、京东自营店、抖音旗舰店、小红书旗舰店4个销售渠道"],
 ["任务性质","新品上市日常销售价格发布；不设置大促价、秒杀价、优惠券叠加价或价保方案"],
 ["上市时间",dt_s(LAUNCH_AT)],["报告时间",dt_s(REPORT_AT)],
 ["输出","新品上市销售价格发布报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"目标毛利口径",f"{ENTITY} · 目标毛利测算口径",["口径项","规则","说明"],[
 ["单位总成本","生产成本+包材成本+入库物流成本+质检成本","金额保留2位小数"],
 ["竞品均价","同一SKU的3个竞品报价算术平均，ROUND_HALF_UP保留2位","仅作为上市定位参照，不直接复制竞品价格"],
 ["成本底线价","单位总成本/(1-目标毛利红线-标准综合变动率)","标准综合变动率=13.50%"],
 ["定位目标价","竞品均价×定位系数","定位系数由商品企划按SKU给出"],
 ["上市标准价","MAX(成本底线价,定位目标价)按1元步进向上取整后减0.1元","形成x.9价格点"],
 ["目标毛利额","上市标准价×(1-标准综合变动率)-单位总成本","金额保留2位小数"],
 ["目标毛利率","目标毛利额/上市标准价","百分比保留6位小数"]],
 [18,58,70])
sheet_table(wb,"发布核价口径",f"{ENTITY} · 渠道价格与发布核对口径",["口径项","规则","说明"],[
 ["渠道综合变动率","平台扣点率+支付费率+营销分摊率","按渠道分别计算"],
 ["渠道销售价","上市标准价×授权渠道系数后按1元步进向上取整再减0.1元","渠道价为新品日常销售价"],
 ["渠道毛利额","渠道销售价×(1-渠道综合变动率)-单位总成本","金额保留2位小数"],
 ["渠道毛利率","渠道毛利额/渠道销售价","百分比保留6位小数"],
 ["最低毛利价","单位总成本/(1-目标毛利红线-渠道综合变动率)","渠道销售价不得低于最低毛利价"],
 ["渠道价差率","渠道销售价/上市标准价-1","绝对值不得超过5.00%"],
 ["价格尾数","渠道销售价×10后的整数末位必须为9","即x.9价格点"],
 ["授权系数核验","实际渠道系数与授权渠道系数偏差不得超过2.50%","吸收价格点取整影响"],
 ["发布完成","最终发布价=方案渠道销售价、最终生效时间≤渠道 cutoff、最终状态=已生效","三项同时成立"],
 ["精度","金额Decimal+ROUND_HALF_UP保留2位；百分比保留6位","计数与金额勾稽差必须为0"]],
 [18,62,70])
wb.save(os.path.join(ATT,"附件01_新品定价发布任务书与口径规则.xlsx"))

# 附件02：新品成本与竞品价格台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"新品成本台账",f"{ENTITY} · 2026年11月新品成本与定位台账",
 ["SKU","商品名称","品类","生产成本","包材成本","入库物流成本","质检成本","目标毛利红线","定位系数","规格排序","上市时间"],
 [[p["sku"],p["name"],p["category"],p["mfg"],p["pack"],p["logi"],p["qc"],p["margin_floor"],p["pos_coef"],p["rank"],LAUNCH_AT] for p in PRODUCTS],
 [14,34,12,12,12,14,12,14,10,10,18],{4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:PCT6F,9:INTG,10:INT,11:DTF},
 ["成本为单件口径，单位元；目标毛利红线为新品日常销售价最低毛利要求。"])
comp_rows=[]
source_names=["竞品A旗舰店","竞品B旗舰店","竞品C自营店"]
for p in PRODUCTS:
    for k,price in enumerate(p["comp"]):
        comp_rows.append([f'{p["sku"]}|C{k+1}',p["sku"],p["name"],p["category"],source_names[k],price,date(2026,10,28),"含税含运费"])
sheet_table(wb,"竞品报价明细",f"{ENTITY} · 新品竞品报价明细（2026-10-28采集）",
 ["报价键","SKU","商品名称","品类","竞品来源","竞品报价","采集日期","报价口径"],
 comp_rows,[18,14,34,12,18,12,14,16],{6:NUM2,7:"yyyy-mm-dd"},
 ["每个SKU固定3个竞品报价；报价为日常销售价，不采集大促券后价。"])
sheet_table(wb,"采集口径",f"{ENTITY} · 成本与竞品采集口径",["字段","说明"],[
 ["生产成本","首批量产 BOM 与加工费折算单件成本"],["包材成本","销售包装、外箱与标签折算单件成本"],
 ["入库物流成本","工厂至中心仓运输与装卸折算单件成本"],["质检成本","第三方检测与入库抽检折算单件成本"],
 ["目标毛利红线","品类经营会确定的新品日常价最低毛利率"],["定位系数","商品企划按竞品均价给出的上市定位系数"],
 ["竞品报价","同规格或相近规格竞品日常含税销售价；剔除临期、清仓、直播专享券后价"]],[18,110])
wb.save(os.path.join(ATT,"附件02_新品成本与竞品价格台账.xlsx"))

# 附件03：渠道价盘与价格规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道参数",f"{ENTITY} · 渠道扣点与授权价系数",
 ["渠道","平台扣点率","支付费率","营销分摊率","授权渠道系数","生效前置小时","发布方式"],
 [[ch,c["commission"],c["payment"],c["marketing"],c["coeff"],c["lead_hours"],c["mode"]] for ch,c in CHANNELS.items()],
 [18,12,12,14,14,14,26],{2:PCT6F,3:PCT6F,4:PCT6F,5:INTG,6:INT},
 ["渠道综合变动率=平台扣点率+支付费率+营销分摊率； cutoff=上市时间-生效前置小时。"])
sheet_table(wb,"品类价盘",f"{ENTITY} · 新品品类价盘边界",
 ["品类","价盘下限","价盘上限","适用说明"],
 [[cat,v[0],v[1],"新品上市日常销售价；不用于大促调价"] for cat,v in CATEGORY_BANDS.items()],
 [14,12,12,72],{2:NUM2,3:NUM2})
sheet_table(wb,"价格规则矩阵",f"{ENTITY} · 新品价格规则核验矩阵",
 ["规则代码","规则名称","核验公式/条件","失败处理","规则性质"],[
 ["R1","最低毛利价","渠道销售价≥单位总成本/(1-目标毛利红线-渠道综合变动率)","退回定价方案","阻断"],
 ["R2","渠道价差","|渠道销售价/上市标准价-1|≤5.00%","退回渠道价","阻断"],
 ["R3","品类价盘","品类价盘下限≤上市标准价≤品类价盘上限","退回升降价","阻断"],
 ["R4","价格尾数","渠道销售价×10取整后的末位=9","退回价格点","阻断"],
 ["R5","授权渠道系数","|实际渠道系数-授权渠道系数|≤2.50%","复核取整或系数","阻断"],
 ["R6","发布生效","最终发布价一致且最终生效时间≤渠道cutoff且状态=已生效","回补发布或重新生效","阻断"]],
 [10,18,70,28,12])
wb.save(os.path.join(ATT,"附件03_渠道价盘与价格规则矩阵.xlsx"))

# 附件04：定价审批与上市计划台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批流程",f"{ENTITY} · 新品定价审批流",["顺序","节点","责任岗位","输出","时限"],[
 [1,"成本复核","财务分析师","确认单位总成本","T-12工作日"],[2,"竞品复核","商品企划经理","确认竞品报价有效性","T-10工作日"],
 [3,"定价方案","定价经理","上市标准价与渠道价方案","T-8工作日"],[4,"规则核验","定价总监","最低毛利价/价盘/渠道价核验","T-6工作日"],
 [5,"发布审批","首席商品官","审批发布批次","T-5工作日"],[6,"渠道发布","渠道运营经理","多渠道价格发布","按渠道cutoff"],
 [7,"生效核对","定价经理","最终发布价与生效时间核对","上市当日12:00"]],
 [8,18,18,56,18],{1:INT})
sheet_table(wb,"新品上市计划",f"{ENTITY} · 12个新品上市计划",
 ["SKU","商品名称","品类","上市时间","定价责任","审批责任","发布批次"],
 [[p["sku"],p["name"],p["category"],LAUNCH_AT,"定价经理","定价总监",f'PB-{(i%3)+1}'] for i,p in enumerate(PRODUCTS)],
 [14,34,12,18,14,14,12],{4:DTF})
plan_rows=[]
for c in PRICE_CELLS:
    ch=CHANNELS[c["channel"]]; cutoff=LAUNCH_AT-timedelta(hours=ch["lead_hours"])
    plan_rows.append([c["key"],c["sku"],c["name"],c["channel"],f'PB-{(c["pi"]%3)+1}',ch["mode"],cutoff,"待发布"])
sheet_table(wb,"渠道发布计划",f"{ENTITY} · 多渠道发布计划（48个价格单元）",
 ["发布键","SKU","商品名称","渠道","发布批次","发布方式","计划生效cutoff","计划状态"],
 plan_rows,[28,14,34,16,10,26,18,12],{7:DTF},
 ["计划状态为发布前状态；实际发布结果以附件05发布日志为准。"])
wb.save(os.path.join(ATT,"附件04_定价审批与上市计划台账.xlsx"))

# 附件05：多渠道发布日志与生效核对
wb=openpyxl.Workbook(); wb.remove(wb.active)
pub_rows=[]
for p in PUBS:
    pub_rows.append([p["key"],p["sku"],p["channel"],p["batch"],p["submit_at"],p["first_result"],p["initial_price"],p["initial_eff"],
                     p["final_price"],p["final_eff"],p["final_status"],p["operator"],p["exception_type"]])
sheet_table(wb,"发布日志明细",f"{ENTITY} · 多渠道发布日志与生效核对明细",
 ["发布键","SKU","渠道","发布批次","提交时间","首发结果","首发价","首发生效时间","最终发布价","最终生效时间","最终状态","操作人","异常类型"],
 pub_rows,[28,14,16,10,18,10,12,18,12,18,12,10,20],
 {5:DTF,7:NUM2,8:DTF,9:NUM2,10:DTF},
 ["首发价为空表示首发漏发；最终发布价与最终生效时间为渠道回传事实记录。"])
sheet_table(wb,"状态口径",f"{ENTITY} · 发布状态与异常口径",["字段","口径","说明"],[
 ["首发结果","正常/异常","第一次渠道发布是否按审批价格与计划时间生效"],
 ["已生效","渠道商品页价格已生效","最终状态必须达到已生效"],
 ["首发生效价不一致","渠道首发价与审批渠道销售价不一致","需撤销错误价并重新发布"],
 ["首发漏发","渠道未生成有效价格记录","需补发并核验"],
 ["首发生效超时","首发生效时间晚于渠道cutoff","需提前重发生效"],
 ["发布完成","最终发布价一致、最终生效时间≤cutoff、最终状态=已生效","三项同时成立"]],
 [18,48,70])
sheet_table(wb,"异常处理记录",f"{ENTITY} · 首发异常处理记录",["发布键","异常类型","处理动作","闭环要求"],[
 ["BB-N005|天猫旗舰店","首发生效价不一致","撤销首发价并按审批价重新发布","留存重新发布截图与商品页复核记录"],
 ["BB-N010|京东自营店","首发漏发","补提发布模板并复核供应商协同平台回执","留存平台回执编号"],
 ["BB-N002|抖音旗舰店","首发生效超时","重新设置生效时间并复核商品前台价格","留存生效时间复核记录"]],
 [30,20,58,58])
wb.save(os.path.join(ATT,"附件05_多渠道发布日志与生效核对.xlsx"))

# ---------- deliverable ----------
# 快照行位（公式引用的唯一事实源；行位由数据量决定）
P0, P1 = 7, 7 + len(PRODUCTS) - 1                 # 产品快照行7-18
B0, B1 = 23, 23 + len(CATEGORY_BANDS) - 1         # 价盘快照行23-29
C0, C1 = 34, 34 + len(CHANNELS) - 1               # 渠道快照行34-37
U0, U1 = 43, 43 + len(PUBS) - 1                   # 发布快照行43-90
PS = f"'计算底稿快照'!$A${P0}:$N${P1}"
BS = f"'计算底稿快照'!$A${B0}:$C${B1}"
CS = f"'计算底稿快照'!$A${C0}:$H${C1}"
PUBSNAP = f"'计算底稿快照'!$A${U0}:$M${U1}"
TARGET_SUM = xl_round(sum(p["target_amt"] for p in PRODUCTS), 2)
TARGET_RATE_AVG = sum(TARGET_RATES) / len(TARGET_RATES)
CHANNEL_MRATE_AVG = sum(CHANNEL_MRATES) / len(CHANNEL_MRATES)
MAX_ABSDEV = max(abs(c["deviation"]) for c in PRICE_CELLS)

wb=openpyxl.Workbook(); ws=wb.active; ws.title="定价发布总览"
ws.cell(1,1,f"{ENTITY} · 新品上市销售价格发布报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"新品上市时间",LAUNCH_AT,DTF),(4,"报告核验时间",REPORT_AT,DTF),(5,"标准综合变动率",STD_VAR_RATE,PCT6F),
 (6,"渠道价差上限",DEV_LIMIT,PCT6F),(7,"授权系数容差",COEFF_TOL,PCT6F),(8,"价格点取整步进",PRICE_STEP,INTG),
 (9,"价格点扣减",0.1,NUM2),(10,"价格单元基数",len(PRODUCTS)*len(CHANNELS),INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","结果","口径"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ("新品SKU数",("=COUNTA('目标毛利测算'!A4:A15)",len(PRODUCTS)),INT,"成本与定位台账覆盖"),
 ("发布渠道数",(f"=COUNTA('计算底稿快照'!A{C0}:A{C1})",len(CHANNELS)),INT,"渠道参数覆盖"),
 ("渠道价格单元",("=COUNTA('上市定价方案'!A4:A51)",len(PRICE_CELLS)),INT,"12个SKU×4渠道"),
 ("规则核验通过",('=COUNTIF(\'价格规则核验\'!U4:U51,"通过")',CNT_RULE["通过"]),INT,"五项规则全部通过"),
 ("规则核验退回",('=COUNTIF(\'价格规则核验\'!U4:U51,"退回")',CNT_RULE["退回"]),INT,"阻断规则退回数"),
 ("发布完成",('=COUNTIF(\'多渠道发布核对\'!N4:N51,"发布完成")',CNT_FINAL["发布完成"]),INT,"价一致+按时+已生效"),
 ("发布异常",('=COUNTIF(\'多渠道发布核对\'!N4:N51,"发布异常")',CNT_FINAL["发布异常"]),INT,"最终发布异常数"),
 ("价格一致",('=COUNTIF(\'多渠道发布核对\'!F4:F51,"一致")',sum(1 for p in PUBS if p["price_match"])),INT,"最终发布价=方案价"),
 ("按时生效",('=COUNTIF(\'多渠道发布核对\'!J4:J51,"按时")',sum(1 for p in PUBS if p["on_time"])),INT,"最终生效≤cutoff"),
 ("首发一次通过",('=COUNTIF(\'多渠道发布核对\'!L4:L51,"一次通过")',CNT_FIRST["正常"]),INT,"首次发布正常"),
 ("首发异常修正",('=COUNTIF(\'多渠道发布核对\'!L4:L51,"异常修正")',CNT_FIRST["异常"]),INT,"首次异常且已修正"),
 ("上市标准价合计",("=SUM('目标毛利测算'!H4:H15)",GRAND_STD_PRICE),NUM2,"12个SKU标准价合计"),
 ("单位总成本合计",("=SUM('目标毛利测算'!D4:D15)",GRAND_COST),NUM2,"12个SKU单件成本合计"),
 ("目标毛利额合计",("=SUM('目标毛利测算'!I4:I15)",TARGET_SUM),NUM2,"标准价口径"),
 ("平均目标毛利率",("=AVERAGE('目标毛利测算'!J4:J15)",TARGET_RATE_AVG),PCT6F,"12个SKU简单平均"),
 ("渠道毛利额合计",("=SUM('上市定价方案'!K4:K51)",GRAND_CHANNEL_MARGIN),NUM2,"48个价格单元"),
 ("平均渠道毛利率",("=AVERAGE('上市定价方案'!L4:L51)",CHANNEL_MRATE_AVG),PCT6F,"48个价格单元简单平均"),
 ("最低渠道毛利率",("=MIN('上市定价方案'!L4:L51)",min(CHANNEL_MRATES)),PCT6F,"全渠道最低"),
 ("最高渠道毛利率",("=MAX('上市定价方案'!L4:L51)",max(CHANNEL_MRATES)),PCT6F,"全渠道最高"),
 ("最大价差绝对值",("=MAX('价格规则核验'!V4:V51)",MAX_ABSDEV),PCT6F,"渠道价相对标准价"),
]
for i,(name,val,fmt,note) in enumerate(overview,13):
    put(ws,i,1,name); put(ws,i,2,val,fmt=fmt); put(ws,i,3,note)
autowidth(ws,[24,18,58]); wrap_all(ws,1)

# 目标毛利测算
ws=wb.create_sheet("目标毛利测算")
th=["SKU","商品名称","品类","单位总成本","竞品均价","成本底线价","定位目标价","上市标准价","目标毛利额","目标毛利率","目标毛利红线","毛利缓冲","测算结论"]
ws.cell(1,1,f"{ENTITY} · 新品目标毛利测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(th))
for j,h in enumerate(th,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(PRODUCTS):
    row=4+i
    vals=[p["sku"],
      (f'=VLOOKUP($A{row},{PS},2,FALSE)',p["name"]),
      (f'=VLOOKUP($A{row},{PS},3,FALSE)',p["category"]),
      (f'=ROUND(VLOOKUP($A{row},{PS},4,FALSE)+VLOOKUP($A{row},{PS},5,FALSE)+VLOOKUP($A{row},{PS},6,FALSE)+VLOOKUP($A{row},{PS},7,FALSE),2)',p["cost"]),
      (f'=ROUND(AVERAGE(VLOOKUP($A{row},{PS},8,FALSE),VLOOKUP($A{row},{PS},9,FALSE),VLOOKUP($A{row},{PS},10,FALSE)),2)',p["benchmark"]),
      (f"=D{row}/MAX(1-K{row}-'定价发布总览'!$B$5,0.01)",p["cost_floor"]),
      (f'=E{row}*VLOOKUP($A{row},{PS},12,FALSE)',p["pos_target"]),
      (f"=CEILING(MAX(F{row},G{row}),'定价发布总览'!$B$8)-'定价发布总览'!$B$9",p["std_price"]),
      (f"=ROUND(H{row}*(1-'定价发布总览'!$B$5)-D{row},2)",p["target_amt"]),
      (f"=I{row}/MAX(H{row},1)",p["target_rate"]),
      (f'=VLOOKUP($A{row},{PS},11,FALSE)',p["margin_floor"]),
      (f"=J{row}-K{row}",p["margin_buffer"]),
      (f'=IF(AND(J{row}>=K{row},H{row}>=F{row}),"通过","复核")',"通过")]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:PCT6F,11:PCT6F,12:PCT6F}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"合计/平均",bold=True)
for col,val,fmt in [
 (4,("=SUM(D4:D15)",GRAND_COST),NUM2),(8,("=SUM(H4:H15)",GRAND_STD_PRICE),NUM2),
 (9,("=SUM(I4:I15)",TARGET_SUM),NUM2),(10,("=AVERAGE(J4:J15)",TARGET_RATE_AVG),PCT6F)]:
    put(ws,17,col,val,fmt=fmt,bold=True)
autowidth(ws,[14,34,12,13,12,13,13,13,13,13,13,13,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 上市定价方案
ws=wb.create_sheet("上市定价方案")
ph=["发布键","SKU","商品名称","品类","渠道","上市标准价","授权渠道系数","渠道销售价","渠道综合变动率","单位总成本","渠道毛利额","渠道毛利率","毛利红线","毛利核验","渠道价差率","价差核验","定价方案结论"]
ws.cell(1,1,f"{ENTITY} · 新品上市多渠道定价方案").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,c in enumerate(PRICE_CELLS):
    row=4+i
    vals=[c["key"],c["sku"],
      (f"=VLOOKUP($B{row},'目标毛利测算'!$A$4:$M$15,2,FALSE)",c["name"]),
      (f"=VLOOKUP($B{row},'目标毛利测算'!$A$4:$M$15,3,FALSE)",c["category"]),
      c["channel"],
      (f"=VLOOKUP($B{row},'目标毛利测算'!$A$4:$M$15,8,FALSE)",c["std_price"]),
      (f'=VLOOKUP($E{row},{CS},5,FALSE)',c["coeff"]),
      (f"=CEILING(F{row}*G{row},'定价发布总览'!$B$8)-'定价发布总览'!$B$9",c["price"]),
      (f'=VLOOKUP($E{row},{CS},2,FALSE)+VLOOKUP($E{row},{CS},3,FALSE)+VLOOKUP($E{row},{CS},4,FALSE)',c["var_rate"]),
      (f"=VLOOKUP($B{row},'目标毛利测算'!$A$4:$M$15,4,FALSE)",c["cost"]),
      (f"=ROUND(H{row}*(1-I{row})-J{row},2)",c["margin_amt"]),
      (f"=K{row}/MAX(H{row},1)",c["margin_rate"]),
      (f"=VLOOKUP($B{row},'目标毛利测算'!$A$4:$M$15,11,FALSE)",c["margin_floor"]),
      (f'=IF(L{row}>=M{row},"通过","失败")',"通过"),
      (f"=H{row}/MAX(F{row},1)-1",c["deviation"]),
      (f'=IF(ABS(O{row})<=\'定价发布总览\'!$B$6,"通过","失败")',"通过"),
      (f'=IF(AND(N{row}="通过",P{row}="通过"),"纳入发布","退回复核")',"纳入发布")]
    fmts={6:NUM2,7:INTG,8:NUM2,9:PCT6F,10:NUM2,11:NUM2,12:PCT6F,13:PCT6F,15:PCT6F}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,54,1,"渠道汇总",bold=True); ws.merge_cells("A54:E54")
for j,h in enumerate(["渠道","价格单元数","渠道销售价合计","渠道毛利额合计","平均渠道毛利率"],1): put(ws,55,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS,56):
    bc=BY_CHANNEL[ch]
    put(ws,idx,1,ch)
    put(ws,idx,2,(f'=COUNTIF($E$4:$E$51,"{ch}")',bc["count"]),fmt=INT)
    put(ws,idx,3,(f'=SUMIF($E$4:$E$51,"{ch}",$H$4:$H$51)',bc["price_sum"]),fmt=NUM2)
    put(ws,idx,4,(f'=SUMIF($E$4:$E$51,"{ch}",$K$4:$K$51)',bc["margin_sum"]),fmt=NUM2)
    put(ws,idx,5,(f'=SUMIF($E$4:$E$51,"{ch}",$L$4:$L$51)/COUNTIF($E$4:$E$51,"{ch}")',bc["avg_margin"]),fmt=PCT6F)
autowidth(ws,[30,14,34,12,16,13,14,13,16,13,13,13,12,10,13,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 价格规则核验
ws=wb.create_sheet("价格规则核验")
rh=["发布键","SKU","渠道","渠道销售价","上市标准价","单位总成本","综合变动率","渠道毛利率","毛利红线","最低毛利价","最低价核验","渠道价差率","价差核验","价盘下限","价盘上限","价盘核验","价格尾数核验","实际渠道系数","授权渠道系数","系数核验","综合核验","价差绝对值"]
ws.cell(1,1,f"{ENTITY} · 新品价格规则核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,c in enumerate(PRICE_CELLS):
    row=4+i; pr=4+i
    vals=[c["key"],c["sku"],c["channel"],
      (f"='上市定价方案'!H{pr}",c["price"]),(f"='上市定价方案'!F{pr}",c["std_price"]),
      (f"='上市定价方案'!J{pr}",c["cost"]),(f"='上市定价方案'!I{pr}",c["var_rate"]),
      (f"='上市定价方案'!L{pr}",c["margin_rate"]),(f"='上市定价方案'!M{pr}",c["margin_floor"]),
      (f"=F{row}/MAX(1-I{row}-G{row},0.01)",c["min_price"]),
      (f'=IF(D{row}>=J{row},"通过","失败")',"通过"),
      (f"='上市定价方案'!O{pr}",c["deviation"]),
      (f'=IF(ABS(L{row})<=\'定价发布总览\'!$B$6,"通过","失败")',"通过"),
      (f"=VLOOKUP('上市定价方案'!D{pr},{BS},2,FALSE)",c["band_low"]),
      (f"=VLOOKUP('上市定价方案'!D{pr},{BS},3,FALSE)",c["band_high"]),
      (f'=IF(AND(E{row}>=N{row},E{row}<=O{row}),"通过","失败")',"通过"),
      (f'=IF(MOD(ROUND(D{row}*10,0),10)=9,"通过","失败")',"通过"),
      (f"=D{row}/MAX(E{row},1)",c["actual_coeff"]),
      (f"='上市定价方案'!G{pr}",c["coeff"]),
      (f'=IF(ABS(R{row}-S{row})<=\'定价发布总览\'!$B$7,"通过","失败")',"通过"),
      (f'=IF(AND(K{row}="通过",M{row}="通过",P{row}="通过",Q{row}="通过",T{row}="通过"),"通过","退回")',"通过"),
      (f"=ABS(L{row})",abs(c["deviation"]))]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:PCT6F,8:PCT6F,9:PCT6F,10:NUM2,12:PCT6F,14:NUM2,15:NUM2,18:INTG,19:INTG,22:PCT6F}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,54,1,"规则通过汇总",bold=True); ws.merge_cells("A54:F54")
for j,h in enumerate(["规则列","通过数","失败/退回数","核验规则"],1): put(ws,55,j,h,bold=True,fill=HDR)
rule_summary=[("K","最低毛利价"),("M","渠道价差"),("P","品类价盘"),("Q","价格尾数"),("T","授权渠道系数"),("U","综合核验")]
for idx,(col,name) in enumerate(rule_summary,56):
    put(ws,idx,1,name)
    put(ws,idx,2,(f'=COUNTIF({col}4:{col}51,"通过")',48),fmt=INT)
    failword = "退回" if col=="U" else "失败"
    put(ws,idx,3,(f'=COUNTIF({col}4:{col}51,"{failword}")',0),fmt=INT)
    put(ws,idx,4,"阻断规则；48个价格单元逐项核验")
autowidth(ws,[30,14,16,12,12,12,13,12,12,13,10,13,10,11,11,10,13,14,14,10,10,13]); wrap_all(ws,1); ws.freeze_panes="A4"

# 多渠道发布核对
ws=wb.create_sheet("多渠道发布核对")
uh=["发布键","SKU","渠道","方案渠道销售价","最终发布价","价格一致性","最终生效时间","生效前置小时","发布cutoff","时效核对","首发结果","首发核对","最终状态","发布结论","异常类型"]
ws.cell(1,1,f"{ENTITY} · 多渠道销售价格发布与生效核对").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(uh))
for j,h in enumerate(uh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,pub in enumerate(PUBS):
    row=4+i; c=PRICE_CELLS[i]; chinfo=CHANNELS[pub["channel"]]
    cutoff_serial=xserial(LAUNCH_AT)-chinfo["lead_hours"]/24.0
    complete = pub["price_match"] and pub["on_time"] and pub["final_status"] == "已生效"
    vals=[pub["key"],pub["sku"],pub["channel"],
      (f"=VLOOKUP($A{row},'上市定价方案'!$A$4:$Q$51,8,FALSE)",c["price"]),
      (f'=VLOOKUP($A{row},{PUBSNAP},9,FALSE)',pub["final_price"]),
      (f'=IF(ROUND(D{row}-E{row},2)=0,"一致","不一致")',"一致"),
      (f'=VLOOKUP($A{row},{PUBSNAP},10,FALSE)',xserial(pub["final_eff"])),
      (f'=VLOOKUP($C{row},{CS},6,FALSE)',chinfo["lead_hours"]),
      (f"='定价发布总览'!$B$3-H{row}/24",cutoff_serial),
      (f'=IF(G{row}<=I{row},"按时","逾期")',"按时"),
      (f'=VLOOKUP($A{row},{PUBSNAP},6,FALSE)',pub["first_result"]),
      (f'=IF(K{row}="正常","一次通过","异常修正")',"一次通过" if pub["first_result"]=="正常" else "异常修正"),
      (f'=VLOOKUP($A{row},{PUBSNAP},11,FALSE)',pub["final_status"]),
      (f'=IF(AND(F{row}="一致",J{row}="按时",M{row}="已生效"),"发布完成","发布异常")',"发布完成" if complete else "发布异常"),
      (f'=VLOOKUP($A{row},{PUBSNAP},13,FALSE)',pub["exception_type"])]
    fmts={4:NUM2,5:NUM2,7:DTF,8:INT,9:DTF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,54,1,"渠道发布汇总",bold=True); ws.merge_cells("A54:F54")
for j,h in enumerate(["渠道","发布完成","价格一致","按时生效","首发一次通过","首发异常修正"],1): put(ws,55,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS,56):
    rows=[p for p in PUBS if p["channel"]==ch]
    put(ws,idx,1,ch)
    put(ws,idx,2,(f'=COUNTIFS($C$4:$C$51,"{ch}",$N$4:$N$51,"发布完成")',12),fmt=INT)
    put(ws,idx,3,(f'=COUNTIFS($C$4:$C$51,"{ch}",$F$4:$F$51,"一致")',12),fmt=INT)
    put(ws,idx,4,(f'=COUNTIFS($C$4:$C$51,"{ch}",$J$4:$J$51,"按时")',12),fmt=INT)
    put(ws,idx,5,(f'=COUNTIFS($C$4:$C$51,"{ch}",$L$4:$L$51,"一次通过")',sum(1 for p in rows if p["first_result"]=="正常")),fmt=INT)
    put(ws,idx,6,(f'=COUNTIFS($C$4:$C$51,"{ch}",$L$4:$L$51,"异常修正")',sum(1 for p in rows if p["first_result"]=="异常")),fmt=INT)
autowidth(ws,[30,14,16,14,12,11,18,14,18,10,10,12,12,12,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# 发布执行清单
ws=wb.create_sheet("发布执行清单")
eh=["SKU","商品名称","品类","上市标准价","渠道数","价格一致数","按时生效数","发布完成数","首发异常修正数","首发一次通过率","SKU发布结论","异常闭环备注","责任岗位","完成时限"]
ws.cell(1,1,f"{ENTITY} · 新品上市价格发布执行清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(PRODUCTS):
    row=4+i
    rows=[x for x in PUBS if x["sku"]==p["sku"]]
    abn=sum(1 for x in rows if x["first_result"]=="异常")
    complete=sum(1 for x in rows if x["price_match"] and x["on_time"] and x["final_status"]=="已生效")
    vals=[p["sku"],
      (f"=VLOOKUP(A{row},'目标毛利测算'!$A$4:$M$15,2,FALSE)",p["name"]),
      (f"=VLOOKUP(A{row},'目标毛利测算'!$A$4:$M$15,3,FALSE)",p["category"]),
      (f"=VLOOKUP(A{row},'目标毛利测算'!$A$4:$M$15,8,FALSE)",p["std_price"]),
      (f"=COUNTIF('多渠道发布核对'!$B$4:$B$51,A{row})",len(rows)),
      (f"=COUNTIFS('多渠道发布核对'!$B$4:$B$51,A{row},'多渠道发布核对'!$F$4:$F$51,\"一致\")",len(rows)),
      (f"=COUNTIFS('多渠道发布核对'!$B$4:$B$51,A{row},'多渠道发布核对'!$J$4:$J$51,\"按时\")",len(rows)),
      (f"=COUNTIFS('多渠道发布核对'!$B$4:$B$51,A{row},'多渠道发布核对'!$N$4:$N$51,\"发布完成\")",complete),
      (f"=COUNTIFS('多渠道发布核对'!$B$4:$B$51,A{row},'多渠道发布核对'!$L$4:$L$51,\"异常修正\")",abn),
      (f"=(E{row}-I{row})/MAX(E{row},1)",(len(rows)-abn)/len(rows)),
      (f'=IF(AND(E{row}=4,F{row}=E{row},G{row}=E{row},H{row}=E{row}),"全渠道完成","跟进异常")',"全渠道完成"),
      (f'=IF(I{row}>0,"首发异常已闭环，留存复核证据","首发无异常")',"首发异常已闭环，留存复核证据" if abn else "首发无异常"),
      "定价经理+渠道运营经理",LAUNCH_AT]
    fmts={4:NUM2,5:INT,6:INT,7:INT,8:INT,9:INT,10:PCT6F,14:DTF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"执行汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["指标","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
exec_rows=[
 ("全渠道完成SKU",('=COUNTIF(K4:K15,"全渠道完成")',12),"4渠道均完成的新品数"),
 ("有首发异常但闭环SKU",(f'=COUNTIF(L4:L15,"首发异常已闭环，留存复核证据")',3),"首发异常修正数>0；最终均完成"),
 ("首发异常修正单元",("=SUM(I4:I15)",3),"3个价格单元"),
 ("SKU发布结论合计",("=COUNTA(K4:K15)",12),"12个SKU全覆盖"),
]
for i,(name,val,note) in enumerate(exec_rows,19):
    put(ws,i,1,name); put(ws,i,2,val,fmt=INT); put(ws,i,3,note)
autowidth(ws,[14,34,12,13,10,11,11,11,14,14,14,34,24,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["核验项","公式结果","期望值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
cat_sum_formula="+".join([f'SUMIF(\'上市定价方案\'!$D$4:$D$51,"{cat}",\'上市定价方案\'!$K$4:$K$51)' for cat in CATEGORY_BANDS])
checks=[
 ("产品快照行数",(f"=COUNTA('计算底稿快照'!A{P0}:A{P1})",len(PRODUCTS)),len(PRODUCTS),INT,"12个新品SKU"),
 ("竞品报价格数",(f"=COUNTA('计算底稿快照'!H{P0}:J{P1})",len(PRODUCTS)*3),len(PRODUCTS)*3,INT,"12 SKU×3报价"),
 ("品类价盘行数",(f"=COUNTA('计算底稿快照'!A{B0}:A{B1})",len(CATEGORY_BANDS)),len(CATEGORY_BANDS),INT,"7个品类"),
 ("渠道参数行数",(f"=COUNTA('计算底稿快照'!A{C0}:A{C1})",len(CHANNELS)),len(CHANNELS),INT,"4个渠道"),
 ("发布日志行数",(f"=COUNTA('计算底稿快照'!A{U0}:A{U1})",len(PUBS)),len(PUBS),INT,"12 SKU×4渠道"),
 ("目标毛利测算行数",("=COUNTA('目标毛利测算'!A4:A15)",len(PRODUCTS)),len(PRODUCTS),INT,"逐SKU测算"),
 ("渠道价格单元",("=COUNTA('上市定价方案'!A4:A51)",len(PRICE_CELLS)),len(PRICE_CELLS),INT,"12×4=48"),
 ("规则综合通过",('=COUNTIF(\'价格规则核验\'!U4:U51,"通过")',CNT_RULE["通过"]),CNT_RULE["通过"],INT,"五项规则全通过"),
 ("规则综合退回",('=COUNTIF(\'价格规则核验\'!U4:U51,"退回")',CNT_RULE["退回"]),CNT_RULE["退回"],INT,"阻断退回"),
 ("发布完成",('=COUNTIF(\'多渠道发布核对\'!N4:N51,"发布完成")',CNT_FINAL["发布完成"]),CNT_FINAL["发布完成"],INT,"最终完成数"),
 ("发布异常",('=COUNTIF(\'多渠道发布核对\'!N4:N51,"发布异常")',CNT_FINAL["发布异常"]),CNT_FINAL["发布异常"],INT,"最终异常数"),
 ("价格一致",('=COUNTIF(\'多渠道发布核对\'!F4:F51,"一致")',48),48,INT,"最终价=方案价"),
 ("按时生效",('=COUNTIF(\'多渠道发布核对\'!J4:J51,"按时")',48),48,INT,"生效≤cutoff"),
 ("首发一次通过",('=COUNTIF(\'多渠道发布核对\'!L4:L51,"一次通过")',CNT_FIRST["正常"]),CNT_FIRST["正常"],INT,"首次正常"),
 ("首发异常修正",('=COUNTIF(\'多渠道发布核对\'!L4:L51,"异常修正")',CNT_FIRST["异常"]),CNT_FIRST["异常"],INT,"首次异常已修正"),
 ("首发闭环合计",('=COUNTIF(\'多渠道发布核对\'!L4:L51,"一次通过")+COUNTIF(\'多渠道发布核对\'!L4:L51,"异常修正")',48),48,INT,"一次通过+异常修正=48"),
 ("渠道毛利额合计",("=SUM('上市定价方案'!K4:K51)",GRAND_CHANNEL_MARGIN),GRAND_CHANNEL_MARGIN,NUM2,"48个价格单元"),
 ("分渠道毛利额合计",("=SUM('上市定价方案'!D56:D59)",GRAND_CHANNEL_MARGIN),GRAND_CHANNEL_MARGIN,NUM2,"4渠道汇总回加"),
 ("分品类毛利额合计",("=ROUND("+cat_sum_formula+",2)",GRAND_CHANNEL_MARGIN),GRAND_CHANNEL_MARGIN,NUM2,"7品类汇总回加"),
 ("目标毛利额合计",("=SUM('目标毛利测算'!I4:I15)",TARGET_SUM),TARGET_SUM,NUM2,"12个SKU标准价口径"),
]
for i,(name,(fml,expv),expected,fmt,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,expv),fmt=fmt); put(ws,i,3,expected,fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INTG)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,note)
notes=["勾稽要求：分渠道毛利额合计、分品类毛利额合计必须等于48个价格单元渠道毛利额合计，金额勾稽差为0。",
 "计数要求：产品12、渠道4、价格单元48、发布日志48；首发一次通过与异常修正合计48。",
 "本报告只覆盖新品上市日常销售价，不覆盖大促调价、券后价、价保与促销资源核算。"]
for k,n in enumerate(notes,27):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[24,16,14,12,10,68]); wrap_all(ws,1); ws.freeze_panes="A4"

# 计算底稿快照（最后一张；所有公式唯一数据源）
ws=wb.create_sheet("计算底稿快照")
ws.cell(1,1,f"{ENTITY} · 新品定价发布计算底稿快照").font=TF; ws.merge_cells("A1:N1")
ws.cell(3,1,"本表为复算公式唯一数据源：产品快照行7-18、品类价盘行23-29、渠道参数行34-37、发布日志行43-90。快照取自附件02/03/05，口径见附件01。").font=NF
ws.merge_cells("A3:N3"); ws.row_dimensions[3].height=30
ws.cell(5,1,"产品成本、竞品与定位快照").font=HF
prod_headers=["SKU","商品名称","品类","生产成本","包材成本","入库物流成本","质检成本","竞品报价1","竞品报价2","竞品报价3","目标毛利红线","定位系数","规格排序","上市时间"]
for j,h in enumerate(prod_headers,1): put(ws,6,j,h,bold=True,fill=HDR)
for i,p in enumerate(PRODUCTS):
    row=P0+i
    vals=[p["sku"],p["name"],p["category"],p["mfg"],p["pack"],p["logi"],p["qc"],p["comp"][0],p["comp"][1],p["comp"][2],p["margin_floor"],p["pos_coef"],p["rank"],LAUNCH_AT]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:PCT6F,12:INTG,13:INT,14:DTF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(21,1,"品类价盘快照").font=HF
for j,h in enumerate(["品类","价盘下限","价盘上限"],1): put(ws,22,j,h,bold=True,fill=HDR)
for i,(cat,(lo,hi)) in enumerate(CATEGORY_BANDS.items()):
    row=B0+i
    for j,v in enumerate([cat,lo,hi],1): put(ws,row,j,v,fmt=NUM2 if j in (2,3) else None)
ws.cell(32,1,"渠道参数快照").font=HF
for j,h in enumerate(["渠道","平台扣点率","支付费率","营销分摊率","授权渠道系数","生效前置小时","发布方式","价差上限"],1): put(ws,33,j,h,bold=True,fill=HDR)
for i,(ch,c) in enumerate(CHANNELS.items()):
    row=C0+i
    vals=[ch,c["commission"],c["payment"],c["marketing"],c["coeff"],c["lead_hours"],c["mode"],DEV_LIMIT]
    fmts={2:PCT6F,3:PCT6F,4:PCT6F,5:INTG,6:INT,8:PCT6F}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(41,1,"多渠道发布日志快照").font=HF
pub_headers=["发布键","SKU","渠道","发布批次","提交时间","首发结果","首发价","首发生效时间","最终发布价","最终生效时间","最终状态","操作人","异常类型"]
for j,h in enumerate(pub_headers,1): put(ws,42,j,h,bold=True,fill=HDR)
for i,p in enumerate(PUBS):
    row=U0+i
    vals=[p["key"],p["sku"],p["channel"],p["batch"],p["submit_at"],p["first_result"],p["initial_price"],p["initial_eff"],p["final_price"],p["final_eff"],p["final_status"],p["operator"],p["exception_type"]]
    fmts={5:DTF,7:NUM2,8:DTF,9:NUM2,10:DTF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[30,34,14,12,12,14,12,12,12,12,14,12,10,18]); wrap_all(ws,1); ws.freeze_panes="A6"

# 公式语义校验、写盘与缓存回读
semantic_err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",semantic_err)
out=os.path.join(DEL,"新品上市销售价格发布报告.xlsx")
save_cached(wb,out)
cache_err=verify_cached_readback(out)
print("cache_readback_max_error=",cache_err)
print("saved",out)
FORMULA_COUNT=len(EXPECT)

# ---------- stats.json ----------
std_price_text="、".join(f'{p["sku"]} {p["std_price"]:.2f}元' for p in PRODUCTS)
target_range_text=f'{pct6(min(TARGET_RATES))}~{pct6(max(TARGET_RATES))}'
channel_margin_range_text=f'{pct6(min(CHANNEL_MRATES))}~{pct6(max(CHANNEL_MRATES))}'
min_margin_cell=min(PRICE_CELLS,key=lambda c:c["margin_rate"])
max_margin_cell=max(PRICE_CELLS,key=lambda c:c["margin_rate"])
channel_price_text="、".join(f'{ch}{x["price_sum"]:.2f}元' for ch,x in BY_CHANNEL.items())
channel_summary_text="；".join(f'{ch}{x["count"]}个、销售价合计{x["price_sum"]:.2f}元、毛利额{x["margin_sum"]:.2f}元、平均毛利率{pct6(x["avg_margin"])}' for ch,x in BY_CHANNEL.items())
abnormal_text="；".join(f'{p["key"]}（{p["exception_type"]}，最终价{p["final_price"]:.2f}元，{dt_s(p["final_eff"])}生效）' for p in PUBS if p["first_result"]=="异常")
category_margin_text="、".join(f'{cat}{x["margin_sum"]:.2f}元' for cat,x in BY_CATEGORY.items())

stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"s2":S2,"s3":S3,
 "launch_at":dt_s(LAUNCH_AT),"report_at":dt_s(REPORT_AT),
 "products":len(PRODUCTS),"channels":len(CHANNELS),"category_bands":len(CATEGORY_BANDS),
 "competitor_quotes":len(PRODUCTS)*3,"price_cells":len(PRICE_CELLS),"publish_logs":len(PUBS),
 "standard_variable_rate":STD_VAR_RATE,"deviation_limit":DEV_LIMIT,"coefficient_tolerance":COEFF_TOL,
 "unit_cost_total":GRAND_COST,"standard_price_total":GRAND_STD_PRICE,
 "target_margin_amount_total":TARGET_SUM,"target_margin_rate_avg":TARGET_RATE_AVG,
 "target_margin_rate_min":min(TARGET_RATES),"target_margin_rate_max":max(TARGET_RATES),
 "channel_margin_amount_total":GRAND_CHANNEL_MARGIN,"channel_margin_rate_avg":CHANNEL_MRATE_AVG,
 "channel_margin_rate_min":min(CHANNEL_MRATES),"channel_margin_rate_max":max(CHANNEL_MRATES),
 "channel_margin_min_cell":min_margin_cell["key"],"channel_margin_max_cell":max_margin_cell["key"],
 "deviation_min":min(c["deviation"] for c in PRICE_CELLS),"deviation_max":max(c["deviation"] for c in PRICE_CELLS),
 "deviation_abs_max":MAX_ABSDEV,"coefficient_error_max":max(abs(c["actual_coeff"]-c["coeff"]) for c in PRICE_CELLS),
 "rule_counts":{
  "margin_pass":sum(1 for c in PRICE_CELLS if c["margin_pass"]),"deviation_pass":sum(1 for c in PRICE_CELLS if c["dev_pass"]),
  "band_pass":sum(1 for c in PRICE_CELLS if c["band_pass"]),"price_point_pass":sum(1 for c in PRICE_CELLS if c["point_pass"]),
  "coefficient_pass":sum(1 for c in PRICE_CELLS if c["coeff_pass"]),"comprehensive_pass":CNT_RULE["通过"],"comprehensive_return":CNT_RULE["退回"]},
 "publish_counts":{"first_pass_normal":CNT_FIRST["正常"],"first_pass_corrected":CNT_FIRST["异常"],
  "final_complete":CNT_FINAL["发布完成"],"final_exception":CNT_FINAL["发布异常"],
  "price_match":sum(1 for p in PUBS if p["price_match"]),"on_time":sum(1 for p in PUBS if p["on_time"]),
  "closed_total":CNT_FIRST["正常"]+CNT_FIRST["异常"]},
 "margin_reconciliation":{"grand":float(grand_margin_dec),"by_channel":float(channel_margin_dec),
  "by_category":float(category_margin_dec),"diff":MARGIN_CROSS_DIFF},
 "by_channel":BY_CHANNEL,"by_category":BY_CATEGORY,
 "first_pass_exceptions":[{k:(v.isoformat() if isinstance(v,(datetime,date)) else v) for k,v in p.items() if k in ("key","exception_type","initial_price","final_price","final_eff","cutoff")} for p in PUBS if p["first_result"]=="异常"],
 "per_product":[{"sku":p["sku"],"name":p["name"],"category":p["category"],"cost":p["cost"],"benchmark":p["benchmark"],
  "cost_floor":p["cost_floor"],"position_target":p["pos_target"],"standard_price":p["std_price"],
  "target_margin_amount":p["target_amt"],"target_margin_rate":p["target_rate"],"margin_floor":p["margin_floor"],
  "margin_buffer":p["margin_buffer"]} for p in PRODUCTS],
 "per_price_cell":[{"key":c["key"],"sku":c["sku"],"channel":c["channel"],"price":c["price"],"margin_amount":c["margin_amt"],
  "margin_rate":c["margin_rate"],"min_price":c["min_price"],"deviation":c["deviation"],"actual_coeff":c["actual_coeff"],
  "rule_pass":c["rule_pass"]} for c in PRICE_CELLS],
 "formula_count":FORMULA_COUNT,"formula_semantics_max_error":semantic_err,"cache_readback_max_error":cache_err,
 "attachments":["附件01_新品定价发布任务书与口径规则.xlsx","附件02_新品成本与竞品价格台账.xlsx","附件03_渠道价盘与价格规则矩阵.xlsx","附件04_定价审批与上市计划台账.xlsx","附件05_多渠道发布日志与生效核对.xlsx"],
 "deliverable":"新品上市销售价格发布报告.xlsx",
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json ----------
prompt=(f"你是{ENTITY}定价经理。{COMPANY}2026年11月新品上市波次包含12个新品SKU，需在天猫旗舰店、京东自营店、抖音旗舰店、小红书旗舰店4个渠道发布新品上市日常销售价格，输出《新品上市销售价格发布报告.xlsx》，供定价审批、渠道发布与上市生效核对使用。\n\n"
"现提供：附件01新品定价发布任务书与口径规则（目标毛利、成本底线价、上市标准价、渠道销售价、价格规则与发布完成口径）；附件02新品成本与竞品价格台账（12个SKU单件成本、目标毛利红线、定位系数、36条竞品报价）；附件03渠道价盘与价格规则矩阵（4渠道扣点/支付/营销分摊、授权渠道系数、品类价盘与阻断规则）；附件04定价审批与上市计划台账（审批流、上市计划、48个价格单元发布计划）；附件05多渠道发布日志与生效核对（48个价格单元首发结果、最终发布价、最终生效时间、最终状态与异常类型）。\n\n"
"请完成：①测算商品目标毛利：按单位总成本、竞品均价、成本底线价、定位目标价与公司标准综合变动率13.50%测算12个新品上市标准价、目标毛利额与目标毛利率；②制定商品定价方案：按授权渠道系数和x.9价格点生成48个渠道销售价，核算渠道毛利额与渠道毛利率；③核验商品价格规则：逐单元核验最低毛利价、渠道价差≤5.00%、品类价盘、价格尾数、授权渠道系数容差≤2.50%；④发布商品销售价格：核对最终发布价与方案价一致性、最终生效时间与渠道cutoff、最终状态，并复盘首发异常修正闭环；⑤输出SKU级执行清单与统计勾稽，确保12×4=48个价格单元计数闭合、分渠道/分品类毛利额回加差异为0。本题只覆盖新品上市日常销售价，不覆盖大促调价、券后价、价保或促销资源核算。")
attach_list="附件01_新品定价发布任务书与口径规则.xlsx；附件02_新品成本与竞品价格台账.xlsx；附件03_渠道价盘与价格规则矩阵.xlsx；附件04_定价审批与上市计划台账.xlsx；附件05_多渠道发布日志与生效核对.xlsx（5份）"
long_attach1=("本题需要5份附件，因为新品上市定价发布不是单表报价。附件01固化目标毛利、上市标准价、渠道价、五项价格规则与发布完成口径；附件02提供12个新品SKU的成本组件、目标毛利红线、定位系数与36条竞品报价；附件03提供4渠道的扣点/支付/营销分摊、授权渠道系数、品类价盘与阻断规则；附件04提供审批流、上市计划与48个渠道发布单元的计划cutoff；附件05提供48个发布单元的首发结果、最终发布价、最终生效时间、最终状态与异常类型。缺任一附件，目标毛利、渠道价、规则核验、生效核对或异常闭环均不能唯一复算。")
steps=[
 "锁定口径与输入：以附件01为准，单位总成本=生产成本+包材成本+入库物流成本+质检成本；竞品均价为3个报价算术平均并保留2位；标准综合变动率13.50%，本题只处理新品上市日常销售价。",
 "测算商品目标毛利：对12个SKU计算成本底线价=单位总成本/(1-目标毛利红线-标准综合变动率)、定位目标价=竞品均价×定位系数，取高后按1元步进向上取整减0.1元形成上市标准价，再核算目标毛利额、目标毛利率与毛利缓冲。",
 "制定商品定价方案：按渠道授权系数将上市标准价折算为4渠道渠道销售价并落到x.9价格点，结合各渠道扣点率、支付费率、营销分摊率计算48个价格单元的渠道毛利额与渠道毛利率。",
 "核验商品价格规则：逐单元核验最低毛利价、渠道价差绝对值≤5.00%、品类价盘上下限、价格尾数x.9、实际渠道系数与授权系数偏差≤2.50%，五项均为阻断规则。",
 "发布商品销售价格并核对生效：以附件05核对最终发布价是否等于方案渠道销售价、最终生效时间是否≤渠道cutoff、最终状态是否已生效；区分首发一次通过与首发异常修正，输出异常闭环证据要求。",
 "输出执行清单并闭合：按SKU汇总4渠道发布完成情况、首发一次通过率、异常闭环备注与责任岗位；复核12个SKU、4渠道、48个价格单元、48条发布日志、分渠道/分品类毛利额回加与总计差异为0。"
]
golden=(f"《新品上市销售价格发布报告》目标结论\n（{ENTITY} · 12个新品SKU×4渠道 · 上市时间{dt_s(LAUNCH_AT)}）\n\n"
f"一、总体结论\n12个新品SKU、4个销售渠道、48个渠道价格单元完成新品上市日常销售价发布。五项价格规则核验48/48通过、退回0；最终发布完成48/48、发布异常0；最终发布价一致48/48、按时生效48/48。首发一次通过45个、首发异常修正3个，45+3=48闭合。首发异常为{abnormal_text}，上市前均完成修正并留痕。\n\n"
f"二、目标毛利测算\n12个SKU单位总成本合计{money_s(GRAND_COST)}元，上市标准价合计{money_s(GRAND_STD_PRICE)}元，目标毛利额合计{money_s(TARGET_SUM)}元；平均目标毛利率{pct6(TARGET_RATE_AVG)}，区间{target_range_text}。上市标准价：{std_price_text}。\n\n"
f"三、渠道定价方案\n48个价格单元渠道毛利额合计{money_s(GRAND_CHANNEL_MARGIN)}元，平均渠道毛利率{pct6(CHANNEL_MRATE_AVG)}，区间{channel_margin_range_text}。最低渠道毛利率为{min_margin_cell['key']}的{pct6(min_margin_cell['margin_rate'])}，最高为{max_margin_cell['key']}的{pct6(max_margin_cell['margin_rate'])}。分渠道：{channel_summary_text}。\n\n"
f"四、价格规则核验\n最低毛利价、渠道价差、品类价盘、价格尾数、授权渠道系数五项规则均为48/48通过。渠道价差率范围{pct6(min(c['deviation'] for c in PRICE_CELLS))}~{pct6(max(c['deviation'] for c in PRICE_CELLS))}，最大绝对值{pct6(MAX_ABSDEV)}低于5.000000%上限；实际渠道系数与授权系数最大偏差{pct6(max(abs(c['actual_coeff']-c['coeff']) for c in PRICE_CELLS))}低于2.500000%容差。\n\n"
f"五、多渠道发布与生效核对\n4个渠道各12个价格单元最终发布完成。最终发布价与方案价一致48/48，最终生效时间不晚于渠道cutoff 48/48，最终状态均为已生效。3个首发异常均闭环：BB-N005|天猫旗舰店首发生效价不一致、BB-N010|京东自营店首发漏发、BB-N002|抖音旗舰店首发生效超时。\n\n"
f"六、勾稽与执行建议\n计数闭合：12个SKU×4渠道=48个价格单元，发布日志48条，首发一次通过45+异常修正3=48。金额勾稽：渠道毛利额总计{money_s(GRAND_CHANNEL_MARGIN)}元，分渠道回加{money_s(float(channel_margin_dec))}元、分品类回加{money_s(float(category_margin_dec))}元，勾稽差0.00元。分品类毛利额：{category_margin_text}。建议将3个首发异常的复核证据纳入新品定价归档，把低价SKU的渠道系数取整偏差纳入下次价盘校准，并在上市后首周跟踪实际成交价与毛利达成。")
long_attach2=(f"交付物含8张工作表：定价发布总览给出阈值参数、规则/发布/毛利汇总；目标毛利测算保留12个SKU成本、竞品均价、成本底线价、定位目标价、上市标准价与目标毛利；上市定价方案保留48个价格单元渠道价、变动率、毛利额/率与渠道汇总；价格规则核验逐项保留最低毛利价、价差、价盘、尾数、系数与综合核验；多渠道发布核对保留48个单元方案价、最终价、生效时间、cutoff、首发与最终结论；发布执行清单输出12个SKU级执行结论；统计与核验闭合计数和金额勾稽；计算底稿快照保存产品、价盘、渠道与发布日志原始快照供公式唯一引用。全表共{FORMULA_COUNT}个真实公式并带OOXML缓存，压缩会丢失证据链。")
rubrics=[
 ["目标毛利测算口径与结果正确",f"12个SKU均按成本组件合计单位总成本、竞品均价保留2位、成本底线价与定位目标价取高并落x.9价格点；单位总成本合计{money_s(GRAND_COST)}元、上市标准价合计{money_s(GRAND_STD_PRICE)}元、目标毛利额合计{money_s(TARGET_SUM)}元、平均目标毛利率{pct6(TARGET_RATE_AVG)}","目标毛利是定价方案的财务底线，成本漏项、竞品均价精度或价格点规则错一即会导致上市价失真","附件01目标毛利口径、附件02新品成本与竞品价格台账、交付物目标毛利测算","12行测算容差±0；金额±0.01元；毛利率±0.000001","允许调整列顺序，但成本四项、竞品3报价、红线、定位系数、标准变动率13.50%与x.9取整规则必须可追溯","只用竞品价直接定价或不计算目标毛利额/率——目标毛利测算失败"],
 ["上市定价方案制定正确",f"12个SKU上市标准价应为：{std_price_text}；48个渠道价格单元按授权渠道系数折算并落x.9价格点，渠道销售价合计分渠道为{channel_price_text}","上市标准价与渠道价是发布执行的唯一价格源，必须同时体现成本底线、竞争定位、渠道授权系数和价格点规则","附件01口径、附件03渠道参数、交付物目标毛利测算/上市定价方案","12个标准价容差±0.01元；48个渠道价容差±0.01元","允许用不同工作表布局表达，但每个SKU×渠道组合必须有唯一渠道销售价且公式可复算","只给统一零售价不给渠道价，或渠道价未按授权系数和价格点生成——定价方案制定失败"],
 ["渠道毛利核算正确",f"48个价格单元渠道毛利额合计{money_s(GRAND_CHANNEL_MARGIN)}元，平均渠道毛利率{pct6(CHANNEL_MRATE_AVG)}，区间{channel_margin_range_text}；分渠道结果为{channel_summary_text}","渠道扣点、支付费率和营销分摊率差异会改变真实毛利，不能用统一毛利口径替代渠道口径","附件03渠道参数、交付物上市定价方案","毛利额±0.01元；毛利率±0.000001；分渠道计数4×12=48","允许补充贡献利润等管理指标，但不得替代本题渠道毛利额/率口径","漏算任一渠道费用率、用标准变动率替代渠道实际变动率或只汇总不逐单元核算——渠道毛利核算失败"],
 ["价格规则核验完整正确",f"最低毛利价、渠道价差、品类价盘、价格尾数、授权渠道系数五项规则均48/48通过，综合核验通过48、退回0；价差率范围{pct6(min(c['deviation'] for c in PRICE_CELLS))}~{pct6(max(c['deviation'] for c in PRICE_CELLS))}，最大绝对值{pct6(MAX_ABSDEV)}；系数最大偏差{pct6(max(abs(c['actual_coeff']-c['coeff']) for c in PRICE_CELLS))}","五项规则分别控制毛利底线、渠道价盘一致性、品类价盘、价格点与授权系数，缺一项就不是完整合规核验","附件03价格规则矩阵、交付物价格规则核验","五项计数均为48/48，容差±0；价差与系数偏差±0.000001","允许规则列顺序不同，但阈值必须为5.00%价差、2.50%系数容差、x.9尾数和品类价盘上下限","只核验最低毛利价，或未把五项阻断规则汇总为逐单元综合结论——价格规则核验失败"],
 ["多渠道发布与生效核对正确","48个价格单元最终发布完成48、发布异常0；最终发布价一致48、按时生效48、最终状态已生效48；4个渠道各12个价格单元全部完成","发布完成必须同时满足价格一致、时效达标和状态已生效，不能只看是否提交发布","附件04渠道发布计划、附件05发布日志、交付物多渠道发布核对","48/48计数容差±0；每个渠道12/12；生效时间需与渠道cutoff逐一比较","允许增加平台回执截图索引，但三项发布完成条件不可降低","只检查最终价格不检查生效时间或最终状态——发布核对失败"],
 ["首发异常识别与闭环正确",f"首发一次通过45个、异常修正3个、合计48；3个异常必须为{abnormal_text}","首发异常复盘体现发布执行控制能力，异常类型、修正价、修正生效时间与cutoff关系必须一致","附件05发布日志与异常处理记录、交付物多渠道发布核对/发布执行清单","45/3/48计数容差±0；异常SKU与渠道不得错配","允许异常措辞略有差异，但必须能对应首发生效价不一致、首发漏发、首发生效超时三类事实","把首发异常当作最终失败，或漏掉异常已闭环状态——首发异常闭环判定失败"],
 ["计数闭合与金额勾稽正确",f"计数闭合：12个SKU、4渠道、48价格单元、48发布日志、36条竞品报价、7个品类价盘；金额勾稽：渠道毛利额总计{money_s(GRAND_CHANNEL_MARGIN)}元=分渠道回加{money_s(float(channel_margin_dec))}元=分品类回加{money_s(float(category_margin_dec))}元，勾稽差0.00元","计数与金额闭合是定价发布报告可审计的底线，任何十字交叉不一致都说明公式或数据快照断裂","附件01统计口径、交付物统计与核验、上市定价方案渠道汇总","全部计数容差±0；金额勾稽差必须=0.00元","允许增加其他校验项，但不得缺失SKU×渠道、发布日志、分渠道/分品类回加关系","分项合计与总计不符、48个价格单元缺漏或把首发异常排除在发布日志外——勾稽失败"],
 ["金额、比率、日期精度与公式缓存正确",f"金额Decimal+ROUND_HALF_UP保留2位，百分比保留6位；交付物{FORMULA_COUNT}个真实公式均有OOXML缓存，缓存回读最大误差{cache_err}，公式语义独立复算最大误差{semantic_err}","定价结果会被直接发布到渠道，精度、公式与缓存一致性决定结果能否被机器和人工同时复核","附件01精度口径、deliverables/新品上市销售价格发布报告.xlsx","金额±0.01元；百分比±0.000001；缓存回读与语义复算误差必须为0","允许显示千分位或中文日期格式，但底层数值、舍入规则和公式缓存不得改变","硬编码结果、公式无缓存、金额多位小数或百分比不足6位——精度与可追溯失败"],
 ["交付物完整性与附件边界正确","交付物8表完整：定价发布总览/目标毛利测算/上市定价方案/价格规则核验/多渠道发布核对/发布执行清单/统计与核验/计算底稿快照；5份附件只提供输入、规则与日志，不直接给出汇总结论数字","交付物是定价审批、渠道发布和上市核对的执行依据；附件边界清晰才能证明结果由模型计算而非照抄答案","附件01~05、deliverables/新品上市销售价格发布报告.xlsx","8表齐全容差±0；附件5份容差±0；核心结论须能由附件独立复算","允许工作表命名微调，但目标毛利、方案、规则、发布、执行、统计、快照七类功能不得缺失","附件直接给出结论汇总、交付物缺计算底稿快照或关键表无公式——交付物完整性失败"],
 ["新品价盘治理洞察（加分项）",f"提出至少1条基于实算结果的治理洞察，例如：最低渠道毛利率出现在{min_margin_cell['key']}（{pct6(min_margin_cell['margin_rate'])}），仍高于纸尿裤36.000000%红线但缓冲最薄，上市后应优先监控；或低价湿巾/洗涤SKU因x.9取整产生最大系数偏差{pct6(max(abs(c['actual_coeff']-c['coeff']) for c in PRICE_CELLS))}，下次价盘应校准低价段授权系数","治理洞察把一次发布结果转化为后续价盘管理机制，体现从核算、核验到发布复盘的闭环能力","stats.json实算结果、交付物发布执行清单/价格规则核验","洞察必须引用实算数值且与规则判定一致","允许洞察方向不同，但数值必须可由附件和交付物复算，且不得把新品日常价与促销调价混同","给出无数据支撑的泛泛建议——加分项不成立"]
]
spec={
 "tid":TID,"s2":S2,"s3":S3,"industry":INDUSTRY,"meta_hit":True,
 "skill_desc":SKILL_DESC,"roles":ROLES,"ability_options":ABILITY_OPTIONS,"ability_pick":ABILITY_PICK,
 "qualification":"9年母婴零售商品定价与渠道价盘管理经验，主导过新品上市定价、成本毛利测算、多渠道价盘核验与发布生效闭环；熟悉单位成本拆分、竞品均价与定位系数定价、x.9价格点、最低毛利价、品类价盘、渠道价差、授权渠道系数和渠道cutoff核对；能够把成本台账、竞品报价、渠道参数、审批计划与发布日志转化为可审计、可复算的新品上市销售价格发布报告。",
 "prompt":prompt,"attach_list":attach_list,"long_attach1":long_attach1,"steps":steps,"golden":golden,
 "deliverable":"新品上市销售价格发布报告.xlsx（deliverables/，8个工作表：定价发布总览/目标毛利测算/上市定价方案/价格规则核验/多渠道发布核对/发布执行清单/统计与核验/计算底稿快照，真实公式含OOXML缓存）",
 "long_attach2":long_attach2,"rubrics":rubrics,"online":False,"difficulty":"high","position":"定价经理"
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)
print("spec.json written")

# ---------- TASK.md 与 docs/tasks 档案 ----------
TODAY=date.today().isoformat()
ability_md=ABILITY_OPTIONS.replace("|||","\\|\\|\\|")
task_md=f"""---
title: 发布商品销售价格 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布商品销售价格 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_md} [4/4] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}2026年11月新品上市波次包含12个新品SKU，需要在天猫旗舰店、京东自营店、抖音旗舰店、小红书旗舰店4个渠道发布新品上市日常销售价格。任务链路为新品目标毛利测算→上市定价方案制定→价格规则核验（最低毛利价/品类价盘/渠道价差/价格尾数/授权渠道系数）→多渠道销售价格发布与生效核对。场景只覆盖新品上市日常销售价，不覆盖大促调价、券后价、价保或促销资源核算。

## 与同波其他题区隔

- 本题是**新品上市定价发布**（T2），同波T3为618/双11大促调价发布；本题不设置促销价、大促价、券后价或价保方案。
- 本题覆盖4项能力：测算商品目标毛利、制定商品定价方案、核验商品价格规则、发布商品销售价格。
- 核心证据是12个新品SKU成本与竞品输入、4渠道扣点/授权系数、7个品类价盘、48个价格单元规则核验与48条发布日志。
- 首发异常用于检验发布闭环：首发生效价不一致、首发漏发、首发生效超时3类异常最终均修正完成。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3]`，answer.json 能力串合成 `[4/4]` 后缀且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 规模：12个新品SKU×4渠道=48个价格单元；竞品报价36条；品类价盘7行；发布日志48条。
- 目标毛利：单位总成本合计{money_s(GRAND_COST)}元、上市标准价合计{money_s(GRAND_STD_PRICE)}元、目标毛利额合计{money_s(TARGET_SUM)}元、平均目标毛利率{pct6(TARGET_RATE_AVG)}（区间{target_range_text}）。
- 渠道毛利：48单元渠道毛利额合计{money_s(GRAND_CHANNEL_MARGIN)}元、平均渠道毛利率{pct6(CHANNEL_MRATE_AVG)}（区间{channel_margin_range_text}）。
- 规则：最低毛利价/渠道价差/品类价盘/价格尾数/授权渠道系数均48/48通过；综合核验通过48、退回0。
- 价差：渠道价差率范围{pct6(min(c['deviation'] for c in PRICE_CELLS))}~{pct6(max(c['deviation'] for c in PRICE_CELLS))}，最大绝对值{pct6(MAX_ABSDEV)}；授权系数最大偏差{pct6(max(abs(c['actual_coeff']-c['coeff']) for c in PRICE_CELLS))}。
- 发布：最终发布完成48/48、价格一致48/48、按时生效48/48；首发一次通过45、异常修正3，合计48。
- 勾稽：渠道毛利额总计{money_s(GRAND_CHANNEL_MARGIN)}元=分渠道回加{money_s(float(channel_margin_dec))}元=分品类回加{money_s(float(category_margin_dec))}元，金额勾稽差0.00元。
- 交付物：8个工作表，公式{FORMULA_COUNT}个，OOXML缓存{FORMULA_COUNT}个，缓存回读误差{cache_err}，公式语义独立复算误差{semantic_err}。

## 产物清单

- `attachments/`（5）：附件01_新品定价发布任务书与口径规则.xlsx、附件02_新品成本与竞品价格台账.xlsx、附件03_渠道价盘与价格规则矩阵.xlsx、附件04_定价审批与上市计划台账.xlsx、附件05_多渠道发布日志与生效核对.xlsx
- `deliverables/`（1）：新品上市销售价格发布报告.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8") as fo:
    fo.write(task_md)

doc_md=f"""---
title: 发布商品销售价格 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布商品销售价格

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 新品上市销售价格发布：目标毛利测算、上市定价方案、价格规则核验、多渠道发布与生效核对 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：测算商品目标毛利、制定商品定价方案、核验商品价格规则、发布商品销售价格。
- ability_pick=[0,1,2,3]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 定价对象：{ENTITY}2026年11月新品上市波次12个SKU，品类为纸尿裤、拉拉裤、湿巾、洗护、棉柔巾、洗涤、护理垫。
- 渠道：天猫旗舰店、京东自营店、抖音旗舰店、小红书旗舰店，共48个价格单元。
- 目标毛利：单位总成本=生产成本+包材成本+入库物流成本+质检成本；标准综合变动率13.50%；上市标准价由成本底线价与定位目标价取高后落x.9价格点。
- 规则：最低毛利价、渠道价差≤5.00%、品类价盘、x.9价格尾数、授权渠道系数偏差≤2.50%，五项均为阻断规则。
- 发布：最终发布价=方案渠道销售价、最终生效时间≤渠道cutoff、最终状态=已生效，三项同时成立才是发布完成。
- 区隔：本题只做新品上市日常销售价，不做大促调价、券后价、价保或促销资源核算。

## 与同波题目的实质区隔

本题是“发布商品销售价格”P1题（组三meta）的**新品上市定价发布**场景。同波T3使用同一s3与meta，但场景为618/双11大促调价发布，核心在促销目标毛利底线、平台价格规则、价保与批量调价/回滚；本题核心在新品成本-竞品-定位定价、日常价盘合规、多渠道首发与生效核对，二者输入、规则与交付结论不得混用。

## 关键数字（stats.json实算）

- 目标毛利：单位总成本合计{money_s(GRAND_COST)}元、上市标准价合计{money_s(GRAND_STD_PRICE)}元、目标毛利额合计{money_s(TARGET_SUM)}元、平均目标毛利率{pct6(TARGET_RATE_AVG)}。
- 渠道毛利：48单元合计{money_s(GRAND_CHANNEL_MARGIN)}元，平均渠道毛利率{pct6(CHANNEL_MRATE_AVG)}；最低{min_margin_cell['key']} {pct6(min_margin_cell['margin_rate'])}，最高{max_margin_cell['key']} {pct6(max_margin_cell['margin_rate'])}。
- 分渠道：{channel_summary_text}。
- 规则：五项规则均48/48通过；综合核验通过48、退回0；最大价差绝对值{pct6(MAX_ABSDEV)}、授权系数最大偏差{pct6(max(abs(c['actual_coeff']-c['coeff']) for c in PRICE_CELLS))}。
- 发布：最终发布完成48/48、价格一致48/48、按时生效48/48；首发一次通过45、异常修正3（{abnormal_text}）。
- 勾稽：分渠道回加{money_s(float(channel_margin_dec))}元、分品类回加{money_s(float(category_margin_dec))}元，与总额{money_s(GRAND_CHANNEL_MARGIN)}元差异均为0.00元。
- 公式：{FORMULA_COUNT}个；OOXML缓存：{FORMULA_COUNT}个；缓存回读误差{cache_err}；公式语义独立复算误差{semantic_err}。

## 产物清单

- attachments/：附件01_新品定价发布任务书与口径规则.xlsx、附件02_新品成本与竞品价格台账.xlsx、附件03_渠道价盘与价格规则矩阵.xlsx、附件04_定价审批与上市计划台账.xlsx、附件05_多渠道发布日志与生效核对.xlsx
- deliverables/：新品上市销售价格发布报告.xlsx（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
doc_path=os.path.join(ROOT,"docs","tasks",f"{TID}.md")
os.makedirs(os.path.dirname(doc_path),exist_ok=True)
with open(doc_path,"w",encoding="utf-8") as fo:
    fo.write(doc_md)
print("TASK.md/docs task written")
