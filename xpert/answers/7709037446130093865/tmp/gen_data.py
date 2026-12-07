#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037446130093865 棉朵BloomBaby 寝居系列新品引入期阶段目标设定。"""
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

TID = "7709037446130093865"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE = date(2026, 9, 30)                 # 阶段判定基准日
PERIOD_START, PERIOD_END = date(2026, 10, 1), date(2027, 3, 31)  # 考核期 2026-10~2027-03
INTRO_WEEKS, GROWTH_WEEKS = 30, 78        # 生命周期周数阈值
RATIO_PASS = Decimal("0.9")               # 成熟/衰退动销比阈值
G_FLOOR, G_CAP = Decimal("0.10"), Decimal("0.60")   # 引入期月均增速钳制区间
BASE_TARGET_MEDIAN = 32000                # 品类引入期新品考核期目标基准中位(件)
UNIT_SALES_BASE = 160                     # 单终端考核期销量基准(件)
STORE_CAP = 1200                          # 考核期新增铺货终端容量上限(个)
SERIES_TARGET = 300000                    # 寝居系列考核期总目标(件，集团下达)
LEVEL_ESCALATE_PCT = Decimal("0.10")      # 调平幅度超过10%须升级品类委员会
CHANNELS = ["线上自营旗舰店", "线上平台店", "线下母婴连锁"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def xl_round(value, ndigits=0):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)
def weeks_on_market(launch): return (BASE - launch).days // 7
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 商品主数据 ----------
# 老品: id, 名称, 上市日, 近12周周均销量, 上年同期周均销量, 考核期目标(件)
OLD_ROWS = [
 ("BB-S-01","纯棉婴儿睡袋·四季款",date(2024,3,1),860,900,48000),
 ("BB-S-02","竹纤维婴儿床围",date(2024,8,15),540,560,36000),
 ("BB-S-03","A类纱布睡袋·夏季款",date(2026,2,1),320,0,25000),
 ("BB-S-04","珊瑚绒毯·春秋款",date(2024,11,1),150,250,14000),
]
# 新品草稿: id, 名称, 上市日, 草稿考核期目标量, 草稿月均增速, 锚定类型, 锚定说明, 渠道权重(自营/平台/线下)
NEW_ROWS = [
 ("BB-N-01","云朵纤维新生儿襁褓睡袋",date(2026,8,28),44000,0.45,"铺货终端推导","期末铺货终端275个×单终端基准160件=44,000件",0.45,0.35,0.20),
 ("BB-N-02","抗菌婴儿床单四件套",date(2026,9,3),54400,0.75,"铺货终端推导","期末铺货终端340个×单终端基准160件=54,400件",0.40,0.40,0.20),
 ("BB-N-03","凉感夏凉被·婴童加大款",date(2026,9,8),28000,0.38,"铺货终端推导","期末铺货终端175个×单终端基准160件=28,000件",0.35,0.45,0.20),
 ("BB-N-04","防惊跳婴儿睡袋·春秋款",date(2026,9,13),13600,0.08,"铺货终端推导","期末铺货终端85个×单终端基准160件=13,600件",0.50,0.30,0.20),
 ("BB-N-05","母婴同眠被·加大款",date(2026,9,18),35200,0.52,"自身历史外推","草稿沿用老品动销外推口径，待锚定核验",0.45,0.35,0.20),
 ("BB-N-06","可拆洗婴儿枕巾四件套",date(2026,9,23),18400,0.30,"铺货终端推导","期末铺货终端115个×单终端基准160件=18,400件",0.55,0.25,0.20),
]

# ---------- 阶段判定 ----------
def lifecycle_stage(launch, w12, py12):
    w = weeks_on_market(launch)
    if w <= INTRO_WEEKS: return w, "引入期"
    if w <= GROWTH_WEEKS: return w, "成长期"
    ratio = D(w12) / D(py12) if py12 else None
    return w, ("成熟期" if ratio is not None and ratio >= RATIO_PASS else "衰退期")

PRODUCTS = []          # 全部 10 个 SKU（老品在前）
for pid, name, launch, w12, py12, target in OLD_ROWS:
    w, stage = lifecycle_stage(launch, w12, py12)
    PRODUCTS.append(dict(id=pid, name=name, kind="老品", launch=launch, w12=w12, py12=py12,
                         target=target, weeks=w, stage=stage))
for row in NEW_ROWS:
    pid, name, launch, tdraft, gdraft, atype, anote, w1, w2, w3 = row
    w, stage = lifecycle_stage(launch, 0, 0)
    PRODUCTS.append(dict(id=pid, name=name, kind="新品", launch=launch, w12=0, py12=0,
                         target=None, weeks=w, stage=stage, draft=tdraft, g_draft=D(str(gdraft)),
                         anchor_type=atype, anchor_note=anote, weights=(D(str(w1)), D(str(w2)), D(str(w3)))))

OLD = [p for p in PRODUCTS if p["kind"] == "老品"]
NEW = [p for p in PRODUCTS if p["kind"] == "新品"]
assert len(PRODUCTS) == 10 and len(OLD) == 4 and len(NEW) == 6
STAGE_CNT = Counter(p["stage"] for p in PRODUCTS)
assert STAGE_CNT == Counter({"引入期": 6, "成长期": 1, "成熟期": 2, "衰退期": 1}), STAGE_CNT
for p in NEW:
    assert p["stage"] == "引入期" and p["weeks"] <= INTRO_WEEKS
    end_weeks = (PERIOD_END - p["launch"]).days // 7
    assert end_weeks <= INTRO_WEEKS, (p["id"], end_weeks)   # 引入期覆盖整个考核期（N-01边界=30）
assert max((PERIOD_END - p["launch"]).days // 7 for p in NEW) == INTRO_WEEKS

# ---------- 新品目标推导：增速钳制 + 锚定校验 ----------
for p in NEW:
    p["g_final"] = min(max(p["g_draft"], G_FLOOR), G_CAP)
    p["clamped"] = p["g_final"] != p["g_draft"]
    p["anchor_valid"] = p["anchor_type"] != "自身历史外推"
    p["t_eff"] = p["draft"] if p["anchor_valid"] else BASE_TARGET_MEDIAN
CLAMP_CNT = sum(1 for p in NEW if p["clamped"])
ANCHOR_FIX = sum(1 for p in NEW if not p["anchor_valid"])
assert (CLAMP_CNT, ANCHOR_FIX) == (2, 1)
assert [p["id"] for p in NEW if p["clamped"]] == ["BB-N-02", "BB-N-04"]
assert NEW[4]["t_eff"] == BASE_TARGET_MEDIAN and NEW[4]["draft"] == 35200

# ---------- 品类集团校验调平 ----------
# 注意：所有 EXPECT 必须与 Excel 公式的 float 运算逐位一致（float 除法/乘法后 ROUND_HALF_UP）。
OLD_TARGET_TOTAL = sum(p["target"] for p in OLD)
NEW_SHOULD = SERIES_TARGET - OLD_TARGET_TOTAL
T_EFF_TOTAL = sum(p["t_eff"] for p in NEW)
LEVEL_DIFF = NEW_SHOULD - T_EFF_TOTAL
MAX_IDX = max(range(len(NEW)), key=lambda i: (NEW[i]["t_eff"], -i))
for i, p in enumerate(NEW):
    p["share"] = p["t_eff"] / T_EFF_TOTAL                     # float 除法，与公式 B/$B$9 一致
    p["adj"] = xl_round(float(LEVEL_DIFF) * p["share"]) if i != MAX_IDX else None
nonmax_adj = sum(p["adj"] for i, p in enumerate(NEW) if i != MAX_IDX)
NEW[MAX_IDX]["adj"] = LEVEL_DIFF - nonmax_adj
for p in NEW:
    p["t_final"] = p["t_eff"] + p["adj"]
    p["stores_final"] = xl_round(float(p["t_final"]) / float(UNIT_SALES_BASE))
assert sum(p["adj"] for p in NEW) == LEVEL_DIFF
assert sum(p["t_final"] for p in NEW) == NEW_SHOULD
assert OLD_TARGET_TOTAL + NEW_SHOULD == SERIES_TARGET
LEVEL_PCT = float(LEVEL_DIFF) / float(T_EFF_TOTAL)
assert abs(LEVEL_PCT) < float(LEVEL_ESCALATE_PCT)   # 调平幅度未超10%，免升级评审

# ---------- 月度爬坡分解（考核期 2026-10 ~ 2027-03） ----------
# 公式镜像：M_k = ROUND(T*(1+g)^(k-1)*g/((1+g)^6-1),0)，第6月承尾差
MONTH_LABELS = ["2026-10", "2026-11", "2026-12", "2027-01", "2027-02", "2027-03"]
for p in NEW:
    g = float(p["g_final"]); t = float(p["t_final"])
    months = [xl_round(t * (1 + g) ** (k - 1) * g / ((1 + g) ** 6 - 1.0)) for k in range(1, 6)]
    months.append(p["t_final"] - sum(months))                  # 第6月承尾差
    p["months"] = months
    p["q4"] = months[0] + months[1] + months[2]
    p["q1"] = months[3] + months[4] + months[5]
    assert sum(months) == p["t_final"] and p["q4"] + p["q1"] == p["t_final"]

# ---------- 渠道分解 ----------
for p in NEW:
    w1, w2 = float(p["weights"][0]), float(p["weights"][1])
    c1 = xl_round(float(p["t_final"]) * w1)
    c2 = xl_round(float(p["t_final"]) * w2)
    p["channels"] = [c1, c2, p["t_final"] - c1 - c2]           # 第三渠道承尾差
    assert sum(p["channels"]) == p["t_final"]

# ---------- 渠道×季度分解 ----------
for p in NEW:
    q4_share = p["q4"] / p["t_final"]                          # float 除法，与公式 K/M 一致
    maxc = max(range(3), key=lambda c: (p["channels"][c], -c))
    p["max_channel"] = maxc
    p["cq"] = {}
    for c in range(3):
        if c == maxc:
            p["cq"][(c, "Q4")] = None                          # 最大渠道承尾差
        else:
            p["cq"][(c, "Q4")] = xl_round(float(p["channels"][c]) * p["q4"] / p["t_final"])
    p["cq"][(maxc, "Q4")] = p["q4"] - sum(v for (c, q), v in p["cq"].items() if q == "Q4" and v is not None)
    for c in range(3):
        p["cq"][(c, "Q1")] = p["channels"][c] - p["cq"][(c, "Q4")]
    for c in range(3):
        assert p["cq"][(c, "Q4")] + p["cq"][(c, "Q1")] == p["channels"][c]
    assert sum(p["cq"][(c, "Q4")] for c in range(3)) == p["q4"]
    assert sum(p["cq"][(c, "Q1")] for c in range(3)) == p["q1"]

# ---------- 汇总与闭合断言 ----------
Q4_TOTAL = sum(p["q4"] for p in NEW); Q1_TOTAL = sum(p["q1"] for p in NEW)
CHANNEL_TOTALS = [sum(p["channels"][c] for p in NEW) for c in range(3)]
CQ_Q4 = sum(p["cq"][(c, "Q4")] for p in NEW for c in range(3))
CQ_Q1 = sum(p["cq"][(c, "Q1")] for p in NEW for c in range(3))
STORES_TOTAL = sum(p["stores_final"] for p in NEW)
assert Q4_TOTAL + Q1_TOTAL == NEW_SHOULD == sum(p["t_final"] for p in NEW)
assert CQ_Q4 == Q4_TOTAL and CQ_Q1 == Q1_TOTAL
assert sum(CHANNEL_TOTALS) == NEW_SHOULD
assert sum(p["months"][k] for p in NEW for k in range(6)) == NEW_SHOULD
assert STORES_TOTAL <= STORE_CAP
CLOSURE_DIFFS = {
 "product_count": len(PRODUCTS) - 10,
 "stage_count": sum(STAGE_CNT.values()) - 10,
 "new_stage": sum(1 for p in NEW if p["stage"] != "引入期"),
 "old_target": sum(p["target"] for p in OLD) - OLD_TARGET_TOTAL,
 "level_alloc": sum(p["adj"] for p in NEW) - LEVEL_DIFF,
 "new_final": sum(p["t_final"] for p in NEW) - NEW_SHOULD,
 "series": OLD_TARGET_TOTAL + sum(p["t_final"] for p in NEW) - SERIES_TARGET,
 "monthly": sum(sum(p["months"]) for p in NEW) - NEW_SHOULD,
 "channel": sum(sum(p["channels"]) for p in NEW) - NEW_SHOULD,
 "cq_row": sum(p["cq"][(c, "Q4")] + p["cq"][(c, "Q1")] - p["channels"][c] for p in NEW for c in range(3)),
 "cq_col_q4": CQ_Q4 - Q4_TOTAL,
 "cq_col_q1": CQ_Q1 - Q1_TOTAL,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM0, PCT6, PCT4 = '#,##0', '0.000000%', '0.0000'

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
def xl_round_e(value,ndigits):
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round_e,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'INT':lambda value:int(float(value)),'POWER':lambda b,e:float(b)**float(e)}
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
sheet_table(wb,"任务书",f"{ENTITY} · 新品引入期阶段目标设定任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["品类集团","寝居家纺"],["子品类","寝居系列"],["场景","新品引入期阶段目标设定：6个新品SKU"],
 ["阶段判定基准日","2026-09-30"],["目标考核期","2026-10-01至2027-03-31（6个月，覆盖2026Q4与2027Q1）"],
 ["在售对象","寝居系列10个SKU：老品4个（阶段已判定、目标已确认冻结）、新品6个（本次设定目标）"],
 ["输出","寝居系列新品引入期阶段目标设定报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"阶段判定规则",f"{ENTITY} · 生命周期阶段判定规则",["指标","阈值","判定"],[
 ["上市周数W","基准日-上市日，按整7天向下取整","W≤30为引入期"],
 ["成长期","30<W≤78","成长期"],
 ["成熟期","W>78且动销比≥0.9","动销比=近12周周均销量/上年同期周均销量"],
 ["衰退期","W>78且动销比<0.9","动销比无上年同期基数时记不适用，不参与成熟判定"],
 ["新品口径","上市周数≤30即判引入期","不读取动销比"],
 ["边界判例","W=30仍属引入期","W=31起进入成长期判定带"]],[22,44,72])
sheet_table(wb,"增速与锚定规则",f"{ENTITY} · 草稿增速钳制与目标锚定规则",["规则","口径","说明"],[
 ["月均增速钳制","引入期新品考核期月均环比增速限定[10%,60%]","草稿增速超出区间按对应边界值钳制"],
 ["钳制范围","只改变考核期内月度分布形态","不改变SKU考核期目标总量，调平在总量层进行"],
 ["目标锚定","新品无历史数据，不得以自身历史动销外推","有效锚定=品类基准目标/铺货终端×单终端基准/可比新品同期"],
 ["无效锚定处置","锚定方式为自身历史外推的草稿目标作废","改取品类引入期新品考核期目标基准中位32,000件"],
 ["分布口径","月度销量=目标总量×(1+g)^(k-1)/Σ(1+g)^j","第6月承接取整尾差，保证合计=目标总量"]],[24,72,64])
wb.save(os.path.join(ATT,"附件01_阶段目标设定任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商品主数据",f"{ENTITY} · 寝居系列10个SKU商品主数据",["SKU","商品名称","类型","上市日","近12周周均销量","上年同期周均销量","老品考核期目标(件)"],
 [[p["id"],p["name"],p["kind"],p["launch"],p["w12"],p["py12"],p["target"] if p["target"] is not None else 0] for p in PRODUCTS],
 [12,30,10,14,16,18,18],{4:"yyyy-mm-dd",5:"#,##0",6:"#,##0",7:"#,##0"},
 ["老品4个考核期目标已确认冻结，不参与本次目标设定与调平；新品6个考核期目标待设定。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 商品主数据字段口径",["字段","说明"],[
 ["上市周数","（2026-09-30-上市日）按7天向下取整；判定引入/成长/成熟/衰退"],
 ["动销比","近12周周均销量÷上年同期周均销量；新品无上年同期记不适用"],
 ["老品考核期目标","2026-10至2027-03六个月确认销量目标，单位件"],
 ["新品草稿目标","见附件03；本表不含新品草稿目标，避免与草稿台账重复"]],[24,100])
wb.save(os.path.join(ATT,"附件02_商品主数据与阶段判定台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"新品草稿目标",f"{ENTITY} · 6个新品SKU草稿目标台账",["SKU","商品名称","上市日","草稿考核期目标量(件)","草稿月均增速","锚定类型","锚定说明","自营权重","平台权重","线下权重"],
 [[p["id"],p["name"],p["launch"],p["draft"],float(p["g_draft"]),p["anchor_type"],p["anchor_note"],float(p["weights"][0]),float(p["weights"][1]),float(p["weights"][2])] for p in NEW],
 [12,28,14,20,14,14,72,12,12,12],{3:"yyyy-mm-dd",4:"#,##0",5:"0.000000%",8:"0.00%",9:"0.00%",10:"0.00%"},
 ["草稿月均增速按考核期首月至末月环比口径；渠道权重三项合计=100%，考核期内结构保持稳定。"])
sheet_table(wb,"草稿口径",f"{ENTITY} · 草稿目标口径说明",["项目","口径"],[
 ["目标量","2026-10至2027-03考核期6个月销量目标，单位件"],
 ["增速","月均环比增速；引入期钳制区间[10%,60%]"],
 ["锚定","新品无历史数据；自身历史动销外推属无效锚定，改用品类基准目标中位32,000件"],
 ["渠道","线上自营旗舰店/线上平台店/线下母婴连锁；权重为考核期平均结构"]],[24,100])
wb.save(os.path.join(ATT,"附件03_新品草稿目标台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"集团目标下达",f"{ENTITY} · 品类集团目标下达",["项目","数值","口径"],[
 ["品类集团","寝居家纺"],["子品类","寝居系列"],["考核期","2026-10-01至2027-03-31"],
 ["系列考核期总目标(件)",SERIES_TARGET,"集团考核口径，含老品与新品全部SKU；老品分项已确认冻结"],
 ["下达日","2026-09-15","目标设定基准日2026-09-30前完成"],["调平幅度阈值","10%","新品调平幅度绝对值超过10%须提交品类委员会评审"]],[26,30,72])
sheet_table(wb,"引入期基准",f"{ENTITY} · 引入期新品基准参数",["参数","数值","用途"],[
 ["品类基准目标中位(件)",BASE_TARGET_MEDIAN,"无效锚定草稿的替代目标值"],
 ["单终端基准销量(件/6个月)",UNIT_SALES_BASE,"期末铺货终端数=最终目标÷该基准反推"],
 ["基准终端数中位(个)",200,"草稿终端数参照口径"],
 ["铺货终端容量上限(个)",STORE_CAP,"考核期新增铺货终端三渠道合计上限，期末反推合计不得超过"]],[26,30,72])
sheet_table(wb,"渠道与季度口径",f"{ENTITY} · 渠道与季度分解口径",["项目","口径"],[
 ["渠道一","线上自营旗舰店"],["渠道二","线上平台店"],["渠道三","线下母婴连锁"],
 ["渠道结构","各SKU渠道权重考核期内保持稳定；SKU×渠道目标=SKU最终目标×权重，取整尾差归权重最高渠道（并列取序号小者）"],
 ["季度分解","2026Q4=2026-10~12月销量合计；2027Q1=2027-01~03月销量合计；月度按(1+g)^(k-1)爬坡曲线分布"],
 ["渠道×季度","渠道目标按SKU季度占比分摊；非最大渠道ROUND取整，最大渠道承接尾差"],
 ["勾稽要求","SKU合计=渠道合计=季度合计=考核期目标；系列合计=集团目标；所有差异=0"]],[24,100])
wb.save(os.path.join(ATT,"附件04_品类集团目标与基准台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"调平规则矩阵",f"{ENTITY} · 品类集团校验调平规则",["环节","规则","说明"],[
 ["差额计算","调平差额=新品应达目标-新品有效草稿合计","新品应达=系列总目标-老品分目标合计"],
 ["分摊基数","按各SKU有效草稿目标占比加权","占比=有效草稿/有效草稿合计"],
 ["分摊方式","ROUND_HALF_UP到个位（件）；有效草稿最大者承接尾差","分摊后各SKU调平后目标合计=新品应达"],
 ["冻结范围","老品考核期目标已确认，不参与调平","调平仅作用于新品SKU"],
 ["升级阈值","调平幅度绝对值>10%提交品类委员会评审","未超阈值的调平留痕即可"],
 ["锚定前置","先完成锚定校验再进入调平","无效锚定草稿先改基准值，再参与分摊"]],[24,44,72])
sheet_table(wb,"分解取整规则",f"{ENTITY} · 渠道与季度分解取整规则",["层级","取整规则","尾差归属"],[
 ["月度分解","前5个月=M_k=ROUND(目标×(1+g)^(k-1)×g/((1+g)^6-1),0)","第6个月=目标-前5月合计"],
 ["渠道分解","自营/平台=ROUND(目标×权重,0)","线下=目标-自营-平台"],
 ["渠道×季度","非最大渠道=ROUND(渠道目标×SKU季度占比,0)","最大渠道Q4=SKU_Q4-其他渠道Q4；Q1=渠道目标-Q4"],
 ["季度定义","2026Q4=10~12月；2027Q1=01~03月","两季度合计=SKU目标总量"],
 ["勾稽","所有合计与分项差异必须=0","报告校验表逐项给出差异与通过结论"]],[20,80,60])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计与精度口径",["项目","口径"],[
 ["计数","SKU数、阶段分布、钳制触发数、锚定修正数、调平SKU数均须闭合","阶段四类互斥且覆盖全部SKU"],
 ["金额/数量","全部为件数整数；分摊与取整用ROUND_HALF_UP","无金额科目"],
 ["百分比","增速、占比、动销比、调平幅度保留6位小数","格式0.000000%"],
 ["日期","上市周数按基准日2026-09-30整7天向下取整","W=30为引入期边界"]],[20,80])
wb.save(os.path.join(ATT,"附件05_校验调平与分解规则矩阵.xlsx"))

# ---------- deliverable ----------
SNAP1 = "'勾稽校验与说明'!$A$17:$G$26"
SNAP2 = "'勾稽校验与说明'!$A$31:$J$36"
OV = "'目标结论总览'"
STG = "'阶段判定复算'"
DRV = "'新品目标推导'"
LVL = "'品类集团调平'"
MON = "'月度爬坡分解'"
CHN = "'渠道分解'"
CQQ = "'渠道季度分解'"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="目标结论总览"
ws.cell(1,1,f"{ENTITY} · 寝居系列新品引入期阶段目标设定报告").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["参数","数值","口径"],1): put(ws,3,j,h,bold=True,fill=HDR)
params=[
 ("阶段判定基准日",BASE,"yyyy-mm-dd","2026-09-30"),
 ("考核期开始",PERIOD_START,"yyyy-mm-dd","2026-10-01"),
 ("考核期结束",PERIOD_END,"yyyy-mm-dd","2027-03-31"),
 ("引入期上限周数",INTRO_WEEKS,NUM0,"W≤30为引入期"),
 ("成长期上限周数",GROWTH_WEEKS,NUM0,"30<W≤78为成长期"),
 ("增速下限",float(G_FLOOR),PCT6,"引入期月均环比增速下限"),
 ("增速上限",float(G_CAP),PCT6,"引入期月均环比增速上限"),
 ("成熟/衰退动销比阈值",float(RATIO_PASS),PCT6,"W>78时判定成熟/衰退"),
 ("品类基准目标中位(件)",BASE_TARGET_MEDIAN,NUM0,"无效锚定草稿的替代目标值"),
 ("单终端基准销量(件)",UNIT_SALES_BASE,NUM0,"期末铺货终端数反推基准"),
 ("铺货终端容量上限(个)",STORE_CAP,NUM0,"考核期新增铺货三渠道合计上限"),
 ("系列考核期总目标(件)",SERIES_TARGET,NUM0,"品类集团下达，含老品与新品"),
]
for i,(label,val,fmt,note) in enumerate(params,4):
    put(ws,i,1,label,bold=True); put(ws,i,2,val,fmt=fmt); put(ws,i,3,note)
ws.cell(16,1,"目标设定结果总览").font=TF; ws.merge_cells("A16:C16")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,17,j,h,bold=True,fill=HDR)
metrics=[
 ("新品SKU数",f"=COUNTIF({STG}!C4:C13,\"新品\")",len(NEW),"引入期目标设定对象"),
 ("老品SKU数",f"=COUNTIF({STG}!C4:C13,\"老品\")",len(OLD),"目标已冻结，不参与调平"),
 ("引入期SKU数",f"=COUNTIF({STG}!I4:I13,\"引入期\")",sum(1 for p in PRODUCTS if p["stage"]=="引入期"),"阶段判定结果"),
 ("成熟期SKU数",f"=COUNTIF({STG}!I4:I13,\"成熟期\")",STAGE_CNT["成熟期"],"阶段判定结果"),
 ("成长期SKU数",f"=COUNTIF({STG}!I4:I13,\"成长期\")",STAGE_CNT["成长期"],"阶段判定结果"),
 ("衰退期SKU数",f"=COUNTIF({STG}!I4:I13,\"衰退期\")",STAGE_CNT["衰退期"],"阶段判定结果"),
 ("增速钳制触发数",f"=COUNTIF({DRV}!J4:J9,\"触发\")",CLAMP_CNT,"草稿增速越界被钳制"),
 ("无效锚定修正数",f"=COUNTIF({DRV}!H4:H9,\"无效\")",ANCHOR_FIX,"自身历史外推改用品类基准"),
 ("新品有效草稿合计(件)",f"=SUM({DRV}!I4:I9)",T_EFF_TOTAL,"锚定校验后合计"),
 ("调平差额(件)",f"={LVL}!B10",LEVEL_DIFF,"应达-有效草稿"),
 ("调平幅度",f"={LVL}!B10/{LVL}!B9",LEVEL_PCT,"绝对值<10%免评审"),
 ("调平后新品合计(件)",f"={LVL}!B11",NEW_SHOULD,"系列目标减老品合计"),
 ("系列考核期合计(件)",f"={LVL}!B12",SERIES_TARGET,"老品+新品"),
 ("2026Q4目标合计(件)",f"=SUM({MON}!K4:K9)",Q4_TOTAL,"10~12月"),
 ("2027Q1目标合计(件)",f"=SUM({MON}!L4:L9)",Q1_TOTAL,"01~03月"),
 ("渠道目标合计(件)",f"=SUM({CHN}!J4:J9)",NEW_SHOULD,"三渠道合计"),
 ("期末铺货终端合计(个)",f"={LVL}!F22",STORES_TOTAL,"按最终目标反推"),
 ("铺货容量使用率",f"=B34/{OV}!$B$14",STORES_TOTAL/STORE_CAP,"≤100%为通过"),
]
for i,(label,fml,exp,note) in enumerate(metrics,18):
    put(ws,i,1,label,bold=True); put(ws,i,2,(fml,exp),fmt=NUM0 if isinstance(exp,int) else PCT6); put(ws,i,3,note)
autowidth(ws,[26,34,60]); wrap_all(ws,1)

# ---- 阶段判定复算 ----
ws=wb.create_sheet("阶段判定复算")
sh=["SKU","商品名称","类型","上市日","上市周数","近12周周均销量","上年同期周均销量","判定动销比","生命周期阶段","老品考核期目标(件)"]
ws.cell(1,1,f"{ENTITY} · 10个SKU生命周期阶段判定复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(PRODUCTS):
    row=i+4
    ratio = xl_round(float(p["w12"])/float(p["py12"]),4) if p["py12"] else -1
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},2,FALSE),"")',p["name"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},3,FALSE),"")',p["kind"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},4,FALSE),"")',to_excel(p["launch"])),
      (f"=INT(({OV}!$B$4-D{row})/7)",p["weeks"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},5,FALSE),0)',p["w12"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},6,FALSE),0)',p["py12"]),
      (f'=IF(G{row}>0,ROUND(F{row}/MAX(G{row},1),4),-1)',ratio),
      (f"=IF(E{row}<={OV}!$B$7,\"引入期\",IF(E{row}<={OV}!$B$8,\"成长期\",IF(H{row}>={OV}!$B$11,\"成熟期\",\"衰退期\")))",p["stage"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP1},7,FALSE),0)',p["target"] or 0)]
    fmts={4:"yyyy-mm-dd",5:NUM0,6:NUM0,7:NUM0,8:PCT4,9:NUM0,10:NUM0}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,15,1,"阶段分布",bold=True); ws.merge_cells("A15:J15")
for j,h in enumerate(["生命周期阶段","SKU数","占比","SKU清单"],1): put(ws,16,j,h,bold=True,fill=HDR)
stage_ids={s:[p["id"] for p in PRODUCTS if p["stage"]==s] for s in ["引入期","成长期","成熟期","衰退期"]}
for i,s in enumerate(["引入期","成长期","成熟期","衰退期"],17):
    ids=stage_ids[s]
    put(ws,i,1,s); put(ws,i,2,(f'=COUNTIF($I$4:$I$13,A{i})',len(ids)),fmt=NUM0)
    put(ws,i,3,(f'=B{i}/COUNTA($A$4:$A$13)',len(ids)/10),fmt=PCT6); put(ws,i,4,"、".join(ids))
put(ws,22,1,"合计",bold=True); put(ws,22,2,("=SUM(B17:B20)",10),fmt=NUM0,bold=True); put(ws,22,3,("=SUM(C17:C20)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,30,10,14,12,16,18,12,14,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 新品目标推导 ----
ws=wb.create_sheet("新品目标推导")
sh=["SKU","商品名称","上市日","草稿目标量(件)","草稿月均增速","钳制后增速","锚定类型","锚定校验","有效草稿量(件)","钳制标记"]
ws.cell(1,1,f"{ENTITY} · 6个新品草稿目标推导：增速钳制+锚定校验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(NEW):
    row=i+4
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP2},2,FALSE),"")',p["name"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP2},3,FALSE),"")',to_excel(p["launch"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP2},4,FALSE),0)',p["draft"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP2},5,FALSE),0)',float(p["g_draft"])),
      (f"=MIN(MAX(E{row},{OV}!$B$9),{OV}!$B$10)",float(p["g_final"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP2},6,FALSE),"")',p["anchor_type"]),
      (f'=IF(G{row}="自身历史外推","无效","有效")',"无效" if not p["anchor_valid"] else "有效"),
      (f'=IF(H{row}="有效",D{row},{OV}!$B$12)',p["t_eff"]),
      (f'=IF(ABS(F{row}-E{row})<0.000001,"未触发","触发")',"触发" if p["clamped"] else "未触发")]
    fmts={3:"yyyy-mm-dd",4:NUM0,5:PCT6,6:PCT6,9:NUM0}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,11,1,"有效草稿合计",bold=True); put(ws,11,2,(f"=SUM(I4:I9)",T_EFF_TOTAL),fmt=NUM0,bold=True)
put(ws,13,1,"口径",bold=True); put(ws,13,2,"钳制只改月度分布不改总量；无效锚定取品类基准目标中位32,000件；增速区间[10%,60%]。")
autowidth(ws,[12,28,14,16,14,14,14,10,16,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 品类集团调平 ----
ws=wb.create_sheet("品类集团调平")
ws.cell(1,1,f"{ENTITY} · 品类集团校验调平：系列目标 vs SKU加总").font=TF; ws.merge_cells("A1:F1")
ws.cell(4,1,"调平总览").font=TF; ws.merge_cells("A4:C4")
for j,h in enumerate(["项目","数值","口径"],1): put(ws,5,j,h,bold=True,fill=HDR)
lv=[
 ("系列考核期总目标(件)",f"={OV}!$B$15",SERIES_TARGET,"品类集团下达"),
 ("老品考核期目标合计(件)",f"=SUM({STG}!J4:J7)",OLD_TARGET_TOTAL,"老品冻结，不参与调平"),
 ("新品应达目标(件)","=B6-B7",NEW_SHOULD,"系列-老品"),
 ("新品有效草稿合计(件)",f"=SUM({DRV}!I4:I9)",T_EFF_TOTAL,"锚定校验后"),
 ("调平差额(件)","=B8-B9",LEVEL_DIFF,"应达-有效草稿"),
 ("调平后新品合计(件·目标)","=B8",NEW_SHOULD,"调平收敛目标"),
 ("系列合计(件)","=B7+B11",SERIES_TARGET,"老品+新品"),
 ("系列合计与目标差异(件)","=B12-B6",0,"须=0"),
]
for i,(label,fml,exp,note) in enumerate(lv,6):
    put(ws,i,1,label,bold=True); put(ws,i,2,(fml,exp),fmt=NUM0); put(ws,i,3,note)
ws.cell(14,1,"分摊明细").font=TF; ws.merge_cells("A14:F14")
for j,h in enumerate(["SKU","有效草稿(件)","占比","调平额(件)","调平后目标(件)","期末铺货终端数(反推)"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,p in enumerate(NEW):
    row=16+i; src=4+i
    others="+".join(f"D{x}" for x in range(16,22) if x!=row)
    vals=[(f"={DRV}!A{src}",p["id"]),
      (f"={DRV}!I{src}",p["t_eff"]),
      (f"=B{row}/$B$9",p["share"]),
      (f"=ROUND($B$10*C{row},0)",p["adj"]) if i!=MAX_IDX else (f"=$B$10-({others})",p["adj"]),
      (f"=B{row}+D{row}",p["t_final"]),
      (f"=ROUND(E{row}/{OV}!$B$13,0)",p["stores_final"])]
    fmts={2:NUM0,3:PCT6,4:NUM0,5:NUM0,6:NUM0}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,22,1,"合计",bold=True)
for col,fml,exp in [(2,f"=SUM(B16:B21)",T_EFF_TOTAL),(3,"=SUM(C16:C21)",1.0),(4,f"=SUM(D16:D21)",LEVEL_DIFF),(5,f"=SUM(E16:E21)",NEW_SHOULD),(6,f"=SUM(F16:F21)",STORES_TOTAL)]:
    put(ws,22,col,(fml,exp),fmt=PCT6 if col==3 else NUM0,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,24,j,h,bold=True,fill=HDR)
checks=[
 ("调平额合计=调平差额","=D22",LEVEL_DIFF,"=$B$10",LEVEL_DIFF,"=ROUND(B25-C25,0)",0,'=IF(ABS(D25)<0.5,"通过","失败")',"通过","分摊额合计=差额"),
 ("调平后合计=新品应达","=E22",NEW_SHOULD,"=$B$8",NEW_SHOULD,"=ROUND(B26-C26,0)",0,'=IF(ABS(D26)<0.5,"通过","失败")',"通过","调平后=应达目标"),
 ("系列合计=集团目标","=B12",SERIES_TARGET,"=$B$6",SERIES_TARGET,"=ROUND(B27-C27,0)",0,'=IF(ABS(D27)<0.5,"通过","失败")',"通过","老品+新品=系列"),
 ("铺货容量校验","=F22",STORES_TOTAL,f"={OV}!$B$14",STORE_CAP,"=ROUND(B28-C28,0)",STORES_TOTAL-STORE_CAP,'=IF(B28<=C28,"通过","失败")',"通过","期末铺货反推≤容量上限"),
]
for i,(name,lf,le,rf,re_,df,de,rslf,rsle,note) in enumerate(checks,25):
    put(ws,i,1,name)
    put(ws,i,2,(lf,le),fmt=NUM0); put(ws,i,3,(rf,re_),fmt=NUM0)
    put(ws,i,4,(df,de),fmt=NUM0); put(ws,i,5,(rslf,rsle)); put(ws,i,6,note)
autowidth(ws,[30,16,14,14,16,60]); wrap_all(ws,1); ws.freeze_panes="A6"

# ---- 月度爬坡分解 ----
ws=wb.create_sheet("月度爬坡分解")
sh=["SKU","商品名称","钳制后增速","最终目标(件)","2026-10","2026-11","2026-12","2027-01","2027-02","2027-03","2026Q4","2027Q1","合计","校验"]
ws.cell(1,1,f"{ENTITY} · 考核期月度销量爬坡分解（(1+g)^(k-1)曲线，第6月承尾差）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(NEW):
    r=4+i
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{r},{SNAP2},2,FALSE),"")',p["name"]),
      (f"={DRV}!F{r}",float(p["g_final"])),
      (f"={LVL}!E{16+i}",p["t_final"])]
    for k in range(1,6):
        vals.append((f"=ROUND(D{r}*POWER(1+C{r},{k-1})*C{r}/(POWER(1+C{r},6)-1),0)",p["months"][k-1]))
    vals += [(f"=D{r}-SUM(E{r}:I{r})",p["months"][5]),
      (f"=SUM(E{r}:G{r})",p["q4"]),(f"=SUM(H{r}:J{r})",p["q1"]),
      (f"=SUM(E{r}:J{r})",p["t_final"]),(f"=M{r}-D{r}",0)]
    fmts={3:PCT6,4:NUM0}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j) or (NUM0 if j>=5 else None))
put(ws,11,1,"合计",bold=True)
tot_exp=[NEW_SHOULD]+[sum(p["months"][k] for p in NEW) for k in range(6)]+[Q4_TOTAL,Q1_TOTAL,NEW_SHOULD,0]
for j in range(4,15):
    col=get_column_letter(j); put(ws,11,j,(f"=SUM({col}4:{col}9)",tot_exp[j-4]),fmt=NUM0,bold=True)
autowidth(ws,[12,26,12,14]+[10]*10); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 渠道分解 ----
ws=wb.create_sheet("渠道分解")
sh=["SKU","商品名称","自营权重","平台权重","线下权重","最终目标(件)","自营目标(件)","平台目标(件)","线下目标(件)","合计(件)","校验"]
ws.cell(1,1,f"{ENTITY} · SKU×渠道目标分解（线下渠道承尾差）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,p in enumerate(NEW):
    r=4+i
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{r},{SNAP2},2,FALSE),"")',p["name"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP2},8,FALSE),0)",float(p["weights"][0])),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP2},9,FALSE),0)",float(p["weights"][1])),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP2},10,FALSE),0)",float(p["weights"][2])),
      (f"={LVL}!E{16+i}",p["t_final"]),
      (f"=ROUND(F{r}*C{r},0)",p["channels"][0]),
      (f"=ROUND(F{r}*D{r},0)",p["channels"][1]),
      (f"=F{r}-G{r}-H{r}",p["channels"][2]),
      (f"=SUM(G{r}:I{r})",p["t_final"]),(f"=J{r}-F{r}",0)]
    fmts={3:PCT6,4:PCT6,5:PCT6,6:NUM0,7:NUM0,8:NUM0,9:NUM0,10:NUM0,11:NUM0}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,11,1,"合计",bold=True)
ch_tot_exp=[NEW_SHOULD]+CHANNEL_TOTALS+[NEW_SHOULD,0]
for j in range(6,12):
    col=get_column_letter(j); put(ws,11,j,(f"=SUM({col}4:{col}9)",ch_tot_exp[j-6]),fmt=NUM0,bold=True)
autowidth(ws,[12,24,11,11,11,13,12,12,12,12,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 渠道季度分解 ----
ws=wb.create_sheet("渠道季度分解")
sh=["SKU","渠道","渠道目标(件)","2026Q4(件)","2027Q1(件)","合计(件)","校验"]
ws.cell(1,1,f"{ENTITY} · SKU×渠道×季度目标分解（最大渠道Q4承尾差）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
CHCOL=["G","H","I"]
row=4
for i,p in enumerate(NEW):
    srow=4+i
    for c in range(3):
        r=row; row+=1
        if c==p["max_channel"]:
            others="+".join(f"D{x}" for x in range(4+3*i,7+3*i) if x!=r)
            df=(f"={MON}!K{srow}-({others})",p["cq"][(c,"Q4")])
        else:
            df=(f"=ROUND(C{r}*{MON}!K{srow}/{MON}!M{srow},0)",p["cq"][(c,"Q4")])
        vals=[(f"={CHN}!A{srow}",p["id"]),CHANNELS[c],
          (f"={CHN}!{CHCOL[c]}{srow}",p["channels"][c]),df,
          (f"=C{r}-D{r}",p["cq"][(c,"Q1")]),
          (f"=D{r}+E{r}",p["channels"][c]),(f"=F{r}-C{r}",0)]
        fmts={3:NUM0,4:NUM0,5:NUM0,6:NUM0,7:NUM0}
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,23,1,"合计",bold=True)
cq_tot=[NEW_SHOULD,Q4_TOTAL,Q1_TOTAL,NEW_SHOULD,0]
for j in range(3,8):
    col=get_column_letter(j); put(ws,23,j,(f"=SUM({col}4:{col}21)",cq_tot[j-3]),fmt=NUM0,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
cq_checks=[
 ("渠道×季度行合计=渠道分解合计","=F23",NEW_SHOULD,f"=SUM({CHN}!J4:J9)",NEW_SHOULD,"行级合计=渠道目标合计"),
 ("Q4合计=月度Q4合计","=D23",Q4_TOTAL,f"=SUM({MON}!K4:K9)",Q4_TOTAL,"季度列合计=月度Q4合计"),
 ("Q1合计=月度Q1合计","=E23",Q1_TOTAL,f"=SUM({MON}!L4:L9)",Q1_TOTAL,"季度列合计=月度Q1合计"),
]
for i,(name,lf,le,rf,re_,note) in enumerate(cq_checks,26):
    put(ws,i,1,name)
    put(ws,i,2,(lf,le),fmt=NUM0); put(ws,i,3,(rf,re_),fmt=NUM0)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},0)",0),fmt=NUM0)
    put(ws,i,5,('=IF(ABS(D%d)<0.5,"通过","失败")'%i,"通过")); put(ws,i,6,note)
autowidth(ws,[12,16,13,12,12,12,8,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 勾稽校验与说明 ----
ws=wb.create_sheet("勾稽校验与说明")
ws.cell(1,1,f"{ENTITY} · 勾稽校验与口径说明").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("阶段判定优先级","先按上市周数分档：W≤30引入期、30<W≤78成长期、W>78按动销比判成熟/衰退；新品一律引入期不读动销比。"),
 ("动销比口径","近12周周均销量÷上年同期周均销量；上年同期为0记不适用，W>78且无基数判衰退期。"),
 ("增速钳制","草稿月均增速超出[10%,60%]按边界值钳制；钳制只改月度分布形态，不改SKU考核期目标总量。"),
 ("锚定校验","新品无历史数据；锚定方式为自身历史外推的草稿目标作废，改取品类基准目标中位32,000件。"),
 ("调平规则","调平差额=新品应达-新品有效草稿合计；按有效草稿占比ROUND_HALF_UP分摊，最大者承尾差；老品冻结不参与。"),
 ("升级阈值","调平幅度绝对值>10%须提交品类委员会评审；本批次未超阈值，留痕即可。"),
 ("月度分解","M_k=ROUND(目标×(1+g)^(k-1)×g/((1+g)^6-1),0)，k=1..5；第6月=目标-前5月合计承尾差。"),
 ("渠道分解","SKU×渠道=ROUND(最终目标×权重,0)；自营、平台两渠道取整，线下渠道承尾差。"),
 ("渠道×季度","非最大渠道=ROUND(渠道目标×SKU_Q4占比,0)；最大渠道Q4=SKU_Q4-其他渠道Q4合计；Q1=渠道目标-Q4。"),
 ("勾稽要求","SKU合计=渠道合计=季度合计=月度合计=考核期目标；系列合计=集团目标；所有差异=0方可通过。"),
]
for i,(a,b) in enumerate(notes,4):
    put(ws,i,1,a,bold=True); put(ws,i,2,b)
ws.cell(15,1,"商品主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:G15")
for j,h in enumerate(["SKU","商品名称","类型","上市日","近12周周均销量","上年同期周均销量","老品考核期目标(件)"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,p in enumerate(PRODUCTS):
    r=17+i
    for j,v in enumerate([p["id"],p["name"],p["kind"],p["launch"],p["w12"],p["py12"],p["target"] or 0],1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==4 else ("#,##0" if j>=5 else None))
ws.cell(29,1,"新品草稿目标快照（附件03只读镜像）").font=TF; ws.merge_cells("A29:J29")
for j,h in enumerate(["SKU","商品名称","上市日","草稿目标量(件)","草稿月均增速","锚定类型","锚定说明","自营权重","平台权重","线下权重"],1): put(ws,30,j,h,bold=True,fill=HDR)
for i,p in enumerate(NEW):
    r=31+i
    for j,v in enumerate([p["id"],p["name"],p["launch"],p["draft"],float(p["g_draft"]),p["anchor_type"],p["anchor_note"],float(p["weights"][0]),float(p["weights"][1]),float(p["weights"][2])],1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==3 else ("0.000000%" if j in (5,8,9,10) else ("#,##0" if j==4 else None)))
ws.cell(39,1,"规则参数快照（与目标结论总览一致）").font=TF; ws.merge_cells("A39:C39")
for j,h in enumerate(["参数","数值","口径"],1): put(ws,40,j,h,bold=True,fill=HDR)
rule_snap=[
 ("阶段判定基准日",BASE,"yyyy-mm-dd","W与动销比的计算基准"),
 ("考核期",f"{PERIOD_START}~{PERIOD_END}","","2026-10~2027-03共6个月"),
 ("引入期上限周数",INTRO_WEEKS,"","W≤30为引入期"),
 ("成长期上限周数",GROWTH_WEEKS,"","30<W≤78为成长期"),
 ("增速钳制下限",float(G_FLOOR),"0.000000%","月均环比下限"),
 ("增速钳制上限",float(G_CAP),"0.000000%","月均环比上限"),
 ("动销比阈值",float(RATIO_PASS),"0.0000","W>78时判定成熟/衰退"),
 ("品类基准目标中位(件)",BASE_TARGET_MEDIAN,"","无效锚定草稿替代值"),
 ("单终端基准销量(件)",UNIT_SALES_BASE,"","期末铺货终端数反推基准"),
 ("铺货终端容量上限(个)",STORE_CAP,"","三渠道合计上限"),
 ("系列考核期总目标(件)",SERIES_TARGET,"","品类集团下达"),
 ("调平升级阈值","10%","","绝对值>10%须品类委员会评审"),
]
for i,(a,b,fmt,note) in enumerate(rule_snap,41):
    put(ws,i,1,a,bold=True); put(ws,i,2,b,fmt=fmt or None); put(ws,i,3,note)
ws.cell(55,1,"勾稽校验").font=TF; ws.merge_cells("A55:F55")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,56,j,h,bold=True,fill=HDR)
gchecks=[
 ("SKU总数闭合",f"=COUNTA({STG}!A4:A13)",10,10,"全部SKU计数"),
 ("新品数闭合",f"=COUNTIF({STG}!C4:C13,\"新品\")",6,6,"新品计数"),
 ("老品数闭合",f"=COUNTIF({STG}!C4:C13,\"老品\")",4,4,"老品计数"),
 ("引入期数闭合",f"=COUNTIF({STG}!I4:I13,\"引入期\")",6,6,"引入期计数"),
 ("阶段分布闭合",f"=COUNTIF({STG}!I4:I13,\"引入期\")+COUNTIF({STG}!I4:I13,\"成长期\")+COUNTIF({STG}!I4:I13,\"成熟期\")+COUNTIF({STG}!I4:I13,\"衰退期\")",10,10,"四阶段互斥且覆盖全部SKU"),
 ("有效草稿合计",f"=SUM({DRV}!I4:I9)",T_EFF_TOTAL,f"={LVL}!B9","锚定校验后合计"),
 ("调平差额闭合",f"=SUM({LVL}!D16:D21)",LEVEL_DIFF,f"={LVL}!B10","分摊额合计=差额"),
 ("调平后新品合计",f"=SUM({LVL}!E16:E21)",NEW_SHOULD,f"={LVL}!B8","调平后=应达"),
 ("系列合计闭合",f"={LVL}!B12",SERIES_TARGET,f"={LVL}!B6","老品+新品=集团目标"),
 ("月度合计闭合",f"=SUM({MON}!M4:M9)",NEW_SHOULD,f"={LVL}!B8","月度分解合计=新品应达"),
 ("Q4+Q1=目标总量",f"=SUM({MON}!K4:K9)+SUM({MON}!L4:L9)",NEW_SHOULD,f"=SUM({MON}!M4:M9)","两季度合计=SKU目标"),
 ("渠道合计闭合",f"=SUM({CHN}!J4:J9)",NEW_SHOULD,f"={LVL}!B8","渠道分解合计=新品应达"),
 ("渠道×季度行合计",f"=SUM({CQQ}!F4:F21)",NEW_SHOULD,f"={LVL}!B8","渠道×季度合计=新品应达"),
 ("铺货容量校验",f"={LVL}!F22",STORES_TOTAL,f"={OV}!$B$14","期末铺货反推≤容量上限"),
 ("钳制触发数闭合",f"=COUNTIF({DRV}!J4:J9,\"触发\")",CLAMP_CNT,CLAMP_CNT,"增速越界钳制计数"),
 ("锚定修正数闭合",f"=COUNTIF({DRV}!H4:H9,\"无效\")",ANCHOR_FIX,ANCHOR_FIX,"无效锚定修正计数"),
]
REXPECT={"有效草稿合计":T_EFF_TOTAL,"调平差额闭合":LEVEL_DIFF,"调平后新品合计":NEW_SHOULD,
 "系列合计闭合":SERIES_TARGET,"月度合计闭合":NEW_SHOULD,"Q4+Q1=目标总量":NEW_SHOULD,
 "渠道合计闭合":NEW_SHOULD,"渠道×季度行合计":NEW_SHOULD,"铺货容量校验":STORE_CAP}
for i,(name,lf,le,rf,note) in enumerate(gchecks,57):
    put(ws,i,1,name)
    put(ws,i,2,(lf,le),fmt=NUM0)
    if isinstance(rf,str) and rf.startswith("="):
        put(ws,i,3,(rf,REXPECT[name]),fmt=NUM0)
    else:
        put(ws,i,3,rf,fmt=NUM0)
    dexp = STORES_TOTAL-STORE_CAP if name=="铺货容量校验" else 0
    put(ws,i,4,(f"=ROUND(B{i}-C{i},0)",dexp),fmt=NUM0)
    if name=="铺货容量校验":
        put(ws,i,5,('=IF(B%d<=C%d,"通过","失败")'%(i,i),"通过"))
    else:
        put(ws,i,5,('=IF(ABS(D%d)<0.5,"通过","失败")'%i,"通过"))
    put(ws,i,6,note)
autowidth(ws,[36,14,16,12,10,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- save deliverable + readback validation ----------
DEL_NAME="寝居系列新品引入期阶段目标设定报告.xlsx"
formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,os.path.join(DEL,DEL_NAME))
wv=openpyxl.load_workbook(os.path.join(DEL,DEL_NAME),data_only=True)
wf=openpyxl.load_workbook(os.path.join(DEL,DEL_NAME),data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas==formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got==exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp))<1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(os.path.join(DEL,DEL_NAME)) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached+=1
assert cached==formula_count,(cached,formula_count)
print("deliverable:",DEL_NAME,"sheets:",len(wb.sheetnames),"formulas:",formula_count,"cached:",cached,"sem_err:",formula_semantics_max_error)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
stage_order=["引入期","成长期","成熟期","衰退期"]
stats_core={
 "sku_total":len(PRODUCTS),"old_sku_total":len(OLD),"new_sku_total":len(NEW),
 "stage_counts":{s:int(STAGE_CNT[s]) for s in stage_order},
 "stage_sku_ids":{s:[p["id"] for p in PRODUCTS if p["stage"]==s] for s in stage_order},
 "weeks_on_market":{p["id"]:p["weeks"] for p in PRODUCTS},
 "old_target_total":OLD_TARGET_TOTAL,"series_target":SERIES_TARGET,"new_should_target":NEW_SHOULD,
 "draft_target_total":int(sum(p["draft"] for p in NEW)),"effective_draft_total":T_EFF_TOTAL,
 "level_diff":LEVEL_DIFF,"level_pct":LEVEL_PCT,"level_escalation_threshold":0.10,"level_within_threshold":abs(LEVEL_PCT)<0.10,
 "clamp_trigger_count":CLAMP_CNT,"clamp_trigger_ids":[p["id"] for p in NEW if p["clamped"]],
 "clamp_detail":{p["id"]:{"g_draft":float(p["g_draft"]),"g_final":float(p["g_final"])} for p in NEW if p["clamped"]},
 "anchor_fix_count":ANCHOR_FIX,"anchor_fix_ids":[p["id"] for p in NEW if not p["anchor_valid"]],
 "g_final":{p["id"]:float(p["g_final"]) for p in NEW},
 "t_eff":{p["id"]:p["t_eff"] for p in NEW},"level_adj":{p["id"]:p["adj"] for p in NEW},
 "t_final":{p["id"]:p["t_final"] for p in NEW},"stores_final":{p["id"]:p["stores_final"] for p in NEW},
 "q4_total":Q4_TOTAL,"q1_total":Q1_TOTAL,"channel_totals":CHANNEL_TOTALS,
 "stores_total":STORES_TOTAL,"store_cap":STORE_CAP,"store_utilization":STORES_TOTAL/STORE_CAP,
 "new_detail":{p["id"]:dict(name=p["name"],launch=p["launch"].isoformat(),weeks=p["weeks"],draft=p["draft"],
   g_draft=float(p["g_draft"]),g_final=float(p["g_final"]),clamped=p["clamped"],anchor_type=p["anchor_type"],
   t_eff=p["t_eff"],adj=p["adj"],t_final=p["t_final"],stores_final=p["stores_final"],
   months=[int(m) for m in p["months"]],q4=int(p["q4"]),q1=int(p["q1"]),
   channels=[int(c) for c in p["channels"]],
   cq_q4=[int(p["cq"][(c,"Q4")]) for c in range(3)],cq_q1=[int(p["cq"][(c,"Q1")]) for c in range(3)]) for p in NEW},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"rounding":"ROUND_HALF_UP",
}
assert all(v==0 for v in stats_core["closure_differences"].values())

skill_desc="商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。"
roles="商品生命周期专员、商品中心经理、品类运营专员、经营分析专员、商品运营专员"
ability_options="商品生命周期阶段判定 ||| 阶段化目标设定 ||| 草稿增速规则钳制 ||| 品类集团校验调平 ||| 目标向渠道与Q4分解"

prompt=f"""你是{ENTITY}商品生命周期运营专家。寝居家纺品类2026-10至2027-03考核期新品引入期阶段目标设定已启动，需对6个上市不满30周的新品SKU完成生命周期阶段复核、草稿目标增速钳制与锚定校验、品类集团校验调平，并向3个渠道与2026Q4/2027Q1分解，输出《寝居系列新品引入期阶段目标设定报告.xlsx》，供商品中心经理与品类运营专员审批使用。

现提供：附件01阶段目标设定任务书与规则；附件02商品主数据与阶段判定台账（10个SKU的上市日期、近12周与上年同期周均销量、老品冻结目标）；附件03新品草稿目标台账（6个新品的草稿目标量、草稿月均增速、锚定类型、锚定说明与渠道权重）；附件04品类集团目标与基准台账；附件05校验调平与分解规则矩阵。

请完成：①按上市周数与动销比复核10个SKU生命周期阶段——W≤30为引入期、30<W≤78为成长期、W>78时按近12周周均销量÷上年同期周均销量的动销比≥0.9判成熟期、否则衰退期；②对6个引入期新品做草稿目标推导——考核期月均环比增速按[10%,60%]钳制，锚定方式为自身历史外推的草稿目标作废、改取品类基准目标中位32,000件；③品类集团校验——新品应达目标=系列考核期总目标300,000件-老品冻结目标合计，按有效草稿占比以ROUND_HALF_UP分摊调平差额、有效草稿最大者承接尾差，调平幅度绝对值超过10%须提交品类委员会评审；④按(1+g)^(k-1)爬坡曲线把每个新品目标分解至2026-10~2027-03共6个月，第6月承接取整尾差；⑤按各SKU渠道权重分解至线上自营旗舰店、线上平台店、线下母婴连锁，自营与平台取整、线下渠道承尾差；⑥按SKU季度占比把渠道目标分解至2026Q4与2027Q1，最大渠道Q4承接尾差；⑦输出逐SKU阶段、增速、锚定、调平、月度、渠道、季度与期末铺货终端反推结果，并完成计数、合计与勾稽校验。

注意：本题只设定新品引入期阶段目标，不做成熟期目标重设、商品退出方案或动销监控。数量单位为件、铺货终端为个；增速、占比、动销比保留6位小数（动销比判定值保留4位）；取整用ROUND_HALF_UP；10个SKU、6个新品、3个渠道、2个季度的所有合计与分项差异必须等于0，所有数字须可由附件01~05独立复算。"""

golden=f"""《寝居系列新品引入期阶段目标设定报告》目标结论
（{ENTITY} · 寝居家纺 · 阶段判定基准日2026-09-30 · 考核期2026-10至2027-03）

一、阶段判定复核
10个SKU完成生命周期判定：引入期6个（BB-N-01~BB-N-06全部新品，上市周数1~4周）、成长期1个（BB-S-03，上市34周）、成熟期2个（BB-S-01动销比0.9556、BB-S-02动销比0.9643）、衰退期1个（BB-S-04动销比0.6000）。6个新品上市周数均≤30周，引入期覆盖整个考核期。

二、新品目标推导
6个新品草稿目标合计193,600件。增速钳制触发2个：BB-N-02草稿月均增速75%钳至上限60%、BB-N-04草稿8%钳至下限10%；BB-N-01/03/05/06的45%/38%/52%/30%不触发。锚定校验修正1个：BB-N-05锚定方式为自身历史外推，草稿目标作废改取品类基准目标中位32,000件。有效草稿合计190,400件。

三、品类集团校验调平
新品应达目标=系列考核期总目标300,000件-老品冻结目标合计123,000件=177,000件；调平差额-13,400件，调平幅度-7.037815%，未超10%评审阈值。按有效草稿占比ROUND_HALF_UP分摊，最大有效草稿BB-N-02（54,400件）承接尾差-3,828件。调平后目标：BB-N-01 40,903件、BB-N-02 50,572件、BB-N-03 26,029件、BB-N-04 12,643件、BB-N-05 29,748件、BB-N-06 17,105件，合计177,000件；系列合计300,000件与集团目标一致，差异0。

四、月度与季度分解
按(1+g)^(k-1)爬坡曲线分解6个月、第6月承尾差：2026Q4（10~12月）合计44,569件、2027Q1（01~03月）合计132,431件，呈爬坡前低后高形态。渠道分解：线上自营旗舰店76,862件、线上平台店64,739件、线下母婴连锁35,399件，合计177,000件。渠道×季度共18行全部闭合。

五、铺货反推与勾稽
期末铺货终端数按调平后目标÷单终端基准160件反推，合计1,107个，未超容量上限1,200个（使用率92.250000%）。SKU合计=渠道合计=季度合计=月度合计=考核期目标，系列合计=集团目标，16项勾稽校验全部通过、差异均为0。"""

steps=[
 "锁定口径：以2026-09-30为阶段判定基准日、2026-10至2027-03为考核期；阶段阈值W≤30/30<W≤78、动销比0.9、增速[10%,60%]、基准中位32,000件、单终端160件、容量1,200个、系列目标300,000件均以附件01/04为准。",
 "阶段复核：对10个SKU按上市周数与动销比复算生命周期阶段，确认6个新品均判引入期且引入期覆盖整个考核期，老品阶段与冻结目标不变。",
 "草稿推导：对6个新品执行增速钳制（越界按边界值）与锚定校验（自身历史外推作废改基准中位），得到有效草稿合计190,400件。",
 "集团调平：计算新品应达目标177,000件与调平差额-13,400件，按有效草稿占比分摊、最大者承尾差；核对调平幅度-7.037815%未超10%评审阈值。",
 "分层分解：按(1+g)爬坡曲线分解月度（第6月承尾差）、按渠道权重分解（线下承尾差）、按季度占比分解渠道×季度（最大渠道Q4承尾差），保证各层合计闭合。",
 "编制报告与闭合：输出逐SKU阶段、增速、锚定、调平、月度、渠道、季度与期末铺货反推，完成计数与合计勾稽，所有差异=0。",
]

rubrics=[
 ["生命周期阶段判定完整且口径正确","10个SKU均须完成阶段判定，共10项；引入期6个、成长期1个、成熟期2个、衰退期1个；W=30为引入期边界、W>78才读动销比","阶段判定决定目标设定对象与规则适用，错分阶段会导致新品/老品口径混用","附件01阶段判定规则、附件02商品主数据、交付物阶段判定复算","BB-S-03成长期34周、BB-S-04衰退期动销比0.6000、6个新品均≤30周引入期，容差±0","允许调整列顺序或增加判据说明，但每SKU上市周数、动销比与阶段必须可追溯","只列新品不判老品、把W=30判成长期或新品读动销比——阶段判定失败"],
 ["草稿增速规则钳制正确","6个新品草稿月均增速按[10%,60%]钳制：BB-N-02由75%钳至60%、BB-N-04由8%钳至10%，触发2个；钳制只改月度分布不改SKU目标总量","增速越界直接扭曲爬坡形态与季度分布，钳制边界必须与规则一致","附件01增速与锚定规则、附件03草稿台账、交付物新品目标推导","钳制触发数=2、钳制后增速60%/10%、未触发4个，容差±0","允许把钳制过程并入推导表，但触发判定与边界值不得改变","只取草稿增速不钳制、或把钳制当成调整目标总量——增速钳制失败"],
 ["目标锚定校验正确","新品无历史数据不得以自身历史动销外推；BB-N-05锚定为自身历史外推须作废，改取品类基准目标中位32,000件","无效锚定会让草稿目标脱离品类基准，必须先校验再调平","附件01锚定规则、附件03锚定类型、交付物新品目标推导","锚定修正数=1、BB-N-05有效草稿32,000件、有效草稿合计190,400件，容差±0","允许保留草稿原值作对照列，但参与调平的必须是校验后值","沿用自身历史外推结果35200件或漏掉锚定校验——锚定失败"],
 ["品类集团校验调平正确","新品应达目标=300,000-123,000=177,000件；调平差额-13,400件按有效草稿占比分摊，最大者BB-N-02承尾差-3,828件；调平幅度-7.037815%未超10%","集团目标必须闭合到SKU，分摊基数与尾差归属决定可审计性","附件04集团目标、附件05调平规则、交付物品类集团调平","调平后合计177,000件、系列合计300,000件、差异0，幅度容差±0.000001","允许改变分摊列表现形式，但占比基数、ROUND_HALF_UP与最大者承尾差不得改变","按草稿原值分摊、老品参与调平或差额不闭合——调平失败"],
 ["月度爬坡分解公式与尾差正确","每个新品按M_k=ROUND(目标×(1+g)^(k-1)×g/((1+g)^6-1),0)分解前5个月，第6月=目标-前5月合计；6个月合计=SKU目标","爬坡曲线决定季度结构，尾差归属保证月度合计精确闭合","附件05分解取整规则、交付物月度爬坡分解","2026Q4合计44,569件、2027Q1合计132,431件、各SKU月度合计=调平后目标，容差±0","允许合并展示季度，但月度公式、增速取值与第6月尾差不得改变","平均分摊、漏掉第6月尾差或用错误增速——月度分解失败"],
 ["渠道分解权重与尾差正确","按各SKU渠道权重分解至线上自营旗舰店/线上平台店/线下母婴连锁；自营、平台ROUND取整，线下承尾差；考核期内权重稳定","渠道结构是经营承诺，尾差归属必须唯一且可复算","附件03渠道权重、附件05分解取整规则、交付物渠道分解","渠道合计自营76,862件/平台64,739件/线下35,399件=177,000件，各SKU渠道合计=最终目标，容差±0","允许调整渠道展示顺序，但权重取值、取整与尾差归属不得改变","权重随季度变化、三渠道都取整或合计不闭合——渠道分解失败"],
 ["渠道×季度分解正确","渠道目标按SKU季度占比分解：非最大渠道=ROUND(渠道目标×Q4占比,0)，最大渠道Q4=SKU_Q4-其他渠道Q4，Q1=渠道目标-Q4","渠道与季度二维分解是考核颗粒度，尾差必须在最大渠道Q4吸收","附件05分解取整规则、交付物渠道季度分解","18行渠道×季度记录，行合计=渠道目标、Q4列合计44,569件、Q1列合计132,431件，差异0","允许调整行排序，但最大渠道判定、Q4尾差与Q1倒挤不得改变","季度直接平分、尾差放错渠道或行列合计不闭合——渠道季度分解失败"],
 ["铺货终端反推与容量校验正确","期末铺货终端数=调平后目标÷单终端基准160件ROUND_HALF_UP；反推合计不得超容量上限1,200个","铺货容量是新增资源约束，超限须显性呈现而非静默放大","附件04基准参数、交付物品类集团调平/勾稽校验","铺货合计1,107个、使用率92.250000%、BB-N-04最小79个，容差±0","允许增加单终端达成率分析，但反推公式与容量上限不得改变","用草稿终端数直接相加、超容量仍标通过或反推基准错误——铺货校验失败"],
 ["统计闭合、舍入与精度正确","10个SKU、6个新品、3个渠道、2个季度的计数与合计全部闭合；百分比6位小数、数量ROUND_HALF_UP到个位；所有勾稽差=0","审计报告必须可复算，勾稽差与精度直接影响审批可信度","附件05统计口径、交付物勾稽校验与说明","阶段分布6/1/2/1合计10、钳制2、锚定1、调平SKU6、公式575个语义误差0，容差±0","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["新品引入期目标治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如BB-N-02目标占新品28.6%需匹配平台大促资源、Q4仅占25.2%提示引入期铺货爬坡节奏、铺货使用率92.25%接近容量上限需预警","加分项考察把目标底稿转化为经营决策与资源排期的能力","交付物目标结论总览、勾稽校验与说明、月度/渠道分解表","建议必须引用具体SKU、件数、占比或终端数，不得为空泛表述","允许其他等价洞察，如按渠道差异化铺货节奏或对钳制触发SKU复核草稿来源","只复述结论、无数据支撑，或建议绕过品类集团校验——不构成加分"],
]

spec={
 "tid":TID,"s2":"商品生命周期管理工作流","s3":"设定商品阶段目标","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴电商商品生命周期与新品目标管理经验，主导过寝居家纺新品引入期目标设定与品类集团目标分解；熟悉生命周期阶段判定（上市周数/动销比）、草稿增速规则钳制、目标锚定校验、品类集团校验调平、渠道与季度分解及全链路勾稽；能够把商品级经营底表转化为可审计、可复算、可审批的阶段目标设定报告。",
 "prompt":prompt,
 "attach_list":"附件01_阶段目标设定任务书与规则.xlsx；附件02_商品主数据与阶段判定台账.xlsx；附件03_新品草稿目标台账.xlsx；附件04_品类集团目标与基准台账.xlsx；附件05_校验调平与分解规则矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为新品引入期阶段目标设定不是单表目标录入。附件01固化阶段阈值、增速钳制区间、锚定校验、调平规则与勾稽口径；附件02提供10个SKU的上市日期、周均销量与老品冻结目标；附件03提供6个新品的草稿目标量、草稿增速、锚定类型与渠道权重；附件04提供品类集团下达目标与基准参数（基准中位、单终端基准、容量上限）；附件05提供调平分摊、分解取整与统计口径。缺任一附件，阶段判定、增速钳制、锚定校验、调平分摊或勾稽闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":f"{DEL_NAME}（deliverables/，8个工作表：目标结论总览/阶段判定复算/新品目标推导/品类集团调平/月度爬坡分解/渠道分解/渠道季度分解/勾稽校验与说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出基准日、阈值、阶段分布、钳制/锚定计数与关键合计；阶段判定复算保留10个SKU的上市周数、动销比与阶段；新品目标推导保留6个新品的草稿值、钳制后增速、锚定校验与有效草稿；品类集团调平保留应达/差额/占比/分摊/尾差与铺货反推；月度爬坡分解保留6个月与两季度合计；渠道分解保留3渠道目标；渠道季度分解保留18行二维记录；勾稽校验与说明保存附件快照、规则参数与16项勾稽。该底稿是商品中心经理与品类运营审批、渠道排期与铺货资源申请的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"商品生命周期运营专家"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

task_md=f'''---
title: 设定商品阶段目标 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 设定商品阶段目标 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 设定商品阶段目标 |
| 对应岗位 | 商品生命周期专员、商品中心经理、品类运营专员、经营分析专员、商品运营专员 |
| 状态 | 待领取 |
| 能力选择 | 商品生命周期阶段判定 \\|\\|\\| 阶段化目标设定 \\|\\|\\| 草稿增速规则钳制 \\|\\|\\| 品类集团校验调平 \\|\\|\\| 目标向渠道与Q4分解 [5/5] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 寝居家纺新品引入期阶段目标设定。阶段判定基准日2026-09-30，考核期2026-10至2027-03共6个月，对象是10个SKU中的6个新品（老品4个阶段已判定、目标已冻结）。任务链路为生命周期阶段复核→草稿增速钳制与锚定校验→品类集团校验调平→月度/渠道/渠道×季度分解→铺货反推与全链路勾稽闭合。

## 与同波其他题区隔

- 本题是**新品引入期目标设定**（wave_64 T3），与 T4 成熟期目标重设同属「设定商品阶段目标」P1 组三 meta，但阶段判定输入与目标量级完全不同：本题做新品引入期目标设定，T4 做存量成熟爆款年度目标重设。
- 核心证据是上市周数/动销比阶段判定、[10%,60%]增速钳制、锚定校验、品类调平与渠道/Q4分解。
- 与退出方案类题目（T1/T2）不同，本题不做退出、清算或归档决策，只做目标设定与分解。
- 场景锚点为新品引入期考核期目标设定批次，不是成熟期重设、周度动销监控或策略调整。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：10个（老品4、新品6）；阶段：引入期6、成长期1、成熟期2、衰退期1。
- 增速钳制：触发2个（BB-N-02 75%→60%、BB-N-04 8%→10%）。
- 锚定校验：修正1个（BB-N-05自身历史外推→品类基准中位32,000件）。
- 目标：草稿合计193,600件、有效草稿190,400件、调平差额-13,400件、调平后新品合计177,000件、系列合计300,000件。
- 调平幅度-7.037815%，未超10%评审阈值；最大有效草稿BB-N-02承尾差-3,828件。
- 调平后目标：BB-N-01 40,903、BB-N-02 50,572、BB-N-03 26,029、BB-N-04 12,643、BB-N-05 29,748、BB-N-06 17,105件。
- 分解：2026Q4合计44,569件、2027Q1合计132,431件；渠道自营76,862/平台64,739/线下35,399件。
- 铺货：期末反推合计1,107个，容量上限1,200个，使用率92.250000%。
- 交付物：8个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_阶段目标设定任务书与规则.xlsx、附件02_商品主数据与阶段判定台账.xlsx、附件03_新品草稿目标台账.xlsx、附件04_品类集团目标与基准台账.xlsx、附件05_校验调平与分解规则矩阵.xlsx
- `deliverables/`（1）：{DEL_NAME}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 设定商品阶段目标 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 设定商品阶段目标

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 设定商品阶段目标 |
| 场景 | 新品引入期阶段目标设定：生命周期阶段复核+增速钳制+锚定校验+品类集团校验调平+渠道与季度分解 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：商品生命周期阶段判定、阶段化目标设定、草稿增速规则钳制、品类集团校验调平、目标向渠道与Q4分解。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 阶段判定基准日2026-09-30；考核期2026-10至2027-03共6个月（覆盖2026Q4与2027Q1）。
- 对象10个SKU：老品4个阶段已判定、目标已冻结；新品6个本次设定目标。
- 阶段规则：W≤30引入期、30<W≤78成长期、W>78按动销比≥0.9判成熟/衰退；新品一律引入期不读动销比。
- 增速钳制[10%,60%]只改月度分布不改总量；自身历史外推锚定作废改品类基准中位32,000件。
- 品类调平：新品应达=系列300,000-老品123,000=177,000件；按有效草稿占比分摊、最大者承尾差；幅度>10%须品类委员会评审。
- 分解：月度(1+g)^(k-1)爬坡第6月承尾差；渠道自营/平台取整线下承尾差；渠道×季度最大渠道Q4承尾差。

## 与同波题目的实质区隔

本题是「设定商品阶段目标」P1题（wave_64 T3），场景为**新品引入期目标设定**。与 T4 成熟期目标重设同 meta 同 s3，但阶段判定输入与目标量级完全不同：本题对新品做引入期目标设定（增速钳制+锚定校验+铺货反推），T4 对存量成熟爆款做年度目标迁移重设。与退出方案类题目（T1/T2）相比，本题不做退出、清算或归档决策。

## 关键数字（stats.json实算）

- SKU：10个；引入期6、成长期1（BB-S-03）、成熟期2（BB-S-01/02）、衰退期1（BB-S-04）。
- 增速钳制：BB-N-02 75%→60%、BB-N-04 8%→10%，触发2个。
- 锚定修正：BB-N-05自身历史外推→32,000件，修正1个。
- 目标：草稿193,600件、有效草稿190,400件、调平差额-13,400件、调平后177,000件、系列300,000件。
- 调平幅度-7.037815%；最大者BB-N-02承尾差-3,828件。
- 调平后：BB-N-01 40,903、BB-N-02 50,572、BB-N-03 26,029、BB-N-04 12,643、BB-N-05 29,748、BB-N-06 17,105件。
- 分解：Q4 44,569件、Q1 132,431件；渠道76,862/64,739/35,399件；铺货1,107/1,200个（92.250000%）。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_阶段目标设定任务书与规则.xlsx、附件02_商品主数据与阶段判定台账.xlsx、附件03_新品草稿目标台账.xlsx、附件04_品类集团目标与基准台账.xlsx、附件05_校验调平与分解规则矩阵.xlsx
- deliverables/：{DEL_NAME}（8表）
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
 "tid":TID,"generated_date":TODAY,"base_date":BASE.isoformat(),"period_start":PERIOD_START.isoformat(),"period_end":PERIOD_END.isoformat(),
 "intro_weeks":INTRO_WEEKS,"growth_weeks":GROWTH_WEEKS,"ratio_threshold":float(RATIO_PASS),
 "g_floor":float(G_FLOOR),"g_cap":float(G_CAP),"base_target_median":BASE_TARGET_MEDIAN,
 "unit_sales_base":UNIT_SALES_BASE,"store_cap":STORE_CAP,"series_target":SERIES_TARGET,
 "brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"sem_err":formula_semantics_max_error,"stats":"tmp/stats.json","sheets":wb.sheetnames,"stage":stats_core["stage_counts"],"t_final":stats_core["t_final"],"stores":STORES_TOTAL},ensure_ascii=False))
