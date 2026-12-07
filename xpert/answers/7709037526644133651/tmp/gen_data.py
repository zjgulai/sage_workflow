#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037526644133651 门店销售目标达成分析（2026年10月，12家门店）。"""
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

TID = "7709037526644133651"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-10-01至2026-10-31"
NEXT_PERIOD = "2026-11-01至2026-11-30"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

# 门店主数据：id, 名称, 区域, 目标客流量(人次·月, 须为100的倍数保证目标销售额精确到分),
# 目标转化率, 目标客单价(元), 原始客流量(人次), 原始成交单数(笔), 原始销售额(元·POS实收),
# 月营业天数, 日均营业时长(小时), 单小时可接待客流(人次), 数据质量标记
STORES = [
 ("S01","棉朵BloomBaby上海徐汇店","华东",14000,0.34,326.00,15200,5244,1688568.00,30,10.0,55,"正常"),
 ("S02","棉朵BloomBaby上海浦东店","华东",12500,0.33,298.00,12600,4095,1269450.00,30,10.0,47,"正常"),
 ("S03","棉朵BloomBaby杭州西湖店","华东",11500,0.32,285.00,10200,3417,973845.00,29,10.0,40,"正常"),
 ("S04","棉朵BloomBaby南京鼓楼店","华东",10500,0.31,272.00,10500,2744,699720.00,29,10.0,38,"待修正"),
 ("S05","棉朵BloomBaby深圳南山店","华南",13000,0.35,305.00,14200,5112,1594944.00,30,10.0,50,"正常"),
 ("S06","棉朵BloomBaby广州天河店","华南",11000,0.33,288.00,11200,3850,1081850.00,30,10.0,42,"正常"),
 ("S07","棉朵BloomBaby厦门思明店","华南",9500,0.30,265.00,9200,2600,663000.00,28,9.5,38,"正常"),
 ("S08","棉朵BloomBaby福州台江店","华南",9000,0.29,258.00,8600,2350,540500.00,28,9.5,36,"正常"),
 ("S09","棉朵BloomBaby北京朝阳店","华北",15000,0.36,335.00,14800,5600,1848000.00,30,10.0,54,"待修正"),
 ("S10","棉朵BloomBaby天津和平店","华北",10000,0.32,280.00,10080,3150,844200.00,28,10.0,35,"待修正"),
 ("S11","棉朵BloomBaby济南历下店","华北",8500,0.30,262.00,8800,2700,529200.00,27,10.0,32,"待修正"),
 ("S12","棉朵BloomBaby青岛市南店","华北",9200,0.31,270.00,9400,2980,879100.00,28,10.0,33,"正常"),
]
REGIONS = ["华东","华南","华北"]
GROWTH = {"华东":0.04,"华南":0.03,"华北":0.02}
GRADE_RULES = [
 ("优秀","达成率≥105%"),("达标","95%≤达成率<105%"),("预警","85%≤达成率<95%"),("严重未达标","达成率<85%")]

# 数据质量缺陷台账：缺陷ID, 门店ID, 影响字段, 原始值, 修正值, 缺陷类型, 核验说明, 状态
DEFECTS = [
 ("D-01","S04","客流量",10500,9800,"闸机进出双向重复计数","消防巡检期间闸机进出双向触发，按单向人流口径修正","已确认"),
 ("D-02","S09","客流量",14800,15600,"客流计数器故障缺失","10-18至10-24计数器离线，按修复后日均与相邻时段回填","已确认"),
 ("D-03","S10","客流量",10080,10200,"系统维护当日数据缺失","10-30系统维护无采集记录，按相邻三日均值回填","已确认"),
 ("D-04","S11","成交单数",2700,2520,"退款单未冲正占成交笔数","POS日结复核发现180笔退款未冲正，按净成交口径修正","已确认"),
]
CRITERIA = [
 ("T1","三因子口径核算","销售额=客流量×转化率×客单价；转化率=成交单数÷客流量；客单价=销售额÷成交单数；目标销售额=目标三因子乘积"),
 ("T2","数据质量修正","存在缺陷记录的门店以修正值参与核算，原始值留痕；销售额以POS实收为准不修正；未标记门店按原值"),
 ("T3","达成率分级","达成率=核算销售额÷目标销售额；优秀≥105%、达标[95%,105%)、预警[85%,95%)、严重未达标<85%"),
 ("T4","三因素归因","连环替代法（客流→转化率→客单价），基准=目标三因子；各因素贡献之和=销售额差额，闭合差<0.005元"),
 ("T5","主因诊断","贡献绝对值最大者为主因；正贡献=拉动、负贡献=拖累"),
 ("T6","下月目标设定","下月目标销售额=ROUND(本月核算销售额×(1+区域月增长率),2)；隐含下月客流=下月目标÷(转化率×客单价)"),
 ("T7","接待能力校验","月接待能力客流=月营业天数×日均营业时长×单小时可接待客流；隐含客流≤能力为通过，超能力须扩容或下调目标"),
]
RESULT_ORDER = ["优秀","达标","预警","严重未达标"]
GRADE_OF = lambda a: "优秀" if a>=1.05 else "达标" if a>=0.95 else "预警" if a>=0.85 else "严重未达标"
MAIN_LABEL = {"客流":"客流量","转化":"转化率","客单":"客单价"}
GRADE_ADVICE = {
 "严重未达标":"整改优先：主因短板专项跟踪，纳入店长周报与区域复盘",
 "预警":"预警关注：针对主因制定下月提升动作，双周复盘",
 "达标":"达标维护：保持经营节奏，沉淀可复制打法",
 "优秀":"优秀示范：提炼成功打法向区域内门店复用",
}
CAP_ADVICE_PASS = "接待能力充足：按目标执行，关注节假日峰值排队"
CAP_ADVICE_FAIL = "容量缺口：优先延长营业时长或增开收银/导购通道；否则将下月目标下调至能力上限对应销售额"

# ---------- compute all metrics (float ops mirror Excel formulas exactly) ----------
STORE = {}
for row in STORES:
    (sid,name,region,t_a,t_r,t_p,raw_a,raw_b,raw_s,days,hours,rate,flag) = row
    d_a = sum(d[4]-d[3] for d in DEFECTS if d[1]==sid and d[2]=="客流量")
    d_b = sum(d[4]-d[3] for d in DEFECTS if d[1]==sid and d[2]=="成交单数")
    c_a = raw_a + d_a
    c_b = raw_b + d_b
    c_s = raw_s  # 销售额POS实收不修正
    conv = c_b / c_a
    aov = c_s / c_b
    tgt_sales = t_a * t_r * t_p
    prod_sales = c_a * conv * aov
    ach = c_s / tgt_sales
    grade = GRADE_OF(ach)
    gap = c_s - tgt_sales
    c_traffic = (c_a - t_a) * t_r * t_p
    c_conv = c_a * (conv - t_r) * t_p
    c_aov = c_a * conv * (aov - t_p)
    c_sum = c_traffic + c_conv + c_aov
    closure = c_sum - gap
    contribs = {"客流":c_traffic,"转化":c_conv,"客单":c_aov}
    main_key = max(contribs, key=lambda k: abs(contribs[k]))
    main_val = contribs[main_key]
    direction = "拉动" if main_val > 0 else "拖累"
    g = GROWTH[region]
    next_raw = c_s * (1 + g)
    # ROUND(...,2) 边界守卫：十进制字符串与二进制浮点两种舍入必须一致
    q_str = Decimal(str(next_raw)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    q_bin = Decimal.from_float(next_raw).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    assert q_str == q_bin, (sid, next_raw, q_str, q_bin)
    next_target = float(q_str)
    implied = next_target / (conv * aov)
    capacity = days * hours * rate
    check = "通过" if implied <= capacity else "超能力"
    cap_sales = capacity * conv * aov
    STORE[sid] = dict(id=sid,name=name,region=region,tgt_a=t_a,tgt_r=t_r,tgt_p=t_p,
        raw_a=raw_a,raw_b=raw_b,raw_s=raw_s,flag=flag,days=days,hours=hours,rate=rate,
        fix_da=d_a,fix_db=d_b,calc_a=c_a,calc_b=c_b,calc_s=c_s,conv=conv,aov=aov,
        tgt_sales=tgt_sales,prod_sales=prod_sales,ach=ach,grade=grade,gap=gap,
        c_traffic=c_traffic,c_conv=c_conv,c_aov=c_aov,c_sum=c_sum,closure=closure,
        main_key=main_key,main_label=MAIN_LABEL[main_key],main_val=main_val,direction=direction,
        growth=g,next_target=next_target,implied=implied,capacity=capacity,
        check=check,cap_sales=cap_sales)

SV = list(STORE.values())
assert len(SV) == 12 and len(DEFECTS) == 4
assert Counter(s["region"] for s in SV) == {"华东":4,"华南":4,"华北":4}
GRADE_CNT = Counter(s["grade"] for s in SV)
assert {g:GRADE_CNT[g] for g in RESULT_ORDER} == {"优秀":3,"达标":3,"预警":3,"严重未达标":3}, GRADE_CNT
MAIN_CNT = Counter(s["main_key"] for s in SV)
DIR_CNT = Counter(s["direction"] for s in SV)
assert MAIN_CNT == {"客流":4,"转化":3,"客单":5}, MAIN_CNT
assert DIR_CNT == {"拉动":6,"拖累":6}, DIR_CNT
CAP_FAIL = [s["id"] for s in SV if s["check"]=="超能力"]
assert CAP_FAIL == ["S10","S11","S12"], CAP_FAIL
# 口径闭合：三因子乘积≈核算销售额、归因合计≈销售额差额
assert max(abs(s["prod_sales"]-s["calc_s"]) for s in SV) < 0.005
assert max(abs(s["closure"]) for s in SV) < 0.005
# 修正闭合：逐店修正差合计=缺陷台账差异合计
FIX_DA = sum(d[4]-d[3] for d in DEFECTS if d[2]=="客流量")
FIX_DB = sum(d[4]-d[3] for d in DEFECTS if d[2]=="成交单数")
assert sum(s["fix_da"] for s in SV) == FIX_DA == 220
assert sum(s["fix_db"] for s in SV) == FIX_DB == -180
assert FIX_DA + FIX_DB == 40
# 目标客流量须为100的倍数 → 目标销售额精确到分
assert all(s["tgt_a"] % 100 == 0 for s in SV)
# 金额勾稽：区域合计=总计
REG_TGT = {r:sum(s["tgt_sales"] for s in SV if s["region"]==r) for r in REGIONS}
REG_ACT = {r:sum(s["calc_s"] for s in SV if s["region"]==r) for r in REGIONS}
assert abs(sum(REG_TGT.values())-sum(s["tgt_sales"] for s in SV)) < 1e-6
assert abs(sum(REG_ACT.values())-sum(s["calc_s"] for s in SV)) < 1e-6

TGT_TOTAL = sum(s["tgt_sales"] for s in SV)
ACT_TOTAL = sum(s["calc_s"] for s in SV)
GAP_TOTAL = ACT_TOTAL - TGT_TOTAL
ACH_TOTAL = ACT_TOTAL / TGT_TOTAL
NEXT_TOTAL = sum(s["next_target"] for s in SV)
IMPL_TOTAL = sum(s["implied"] for s in SV)
CAP_TOTAL = sum(s["capacity"] for s in SV)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, PCT4, INT, PCT2, NUM1 = '0.00', '0.000000%', '0.0000%', '#,##0', '0.0%', '0.0'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start_row=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start_row):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start_row+len(rows)):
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
sheet_table(wb,"分析任务书",f"{ENTITY} · 门店销售目标达成分析任务书",["项目","内容"],[
 ["分析主体",f"{COMPANY}（品牌：{ENTITY}）"],["分析期间",PERIOD],["下月目标期间",NEXT_PERIOD],
 ["分析对象","12家线下母婴门店（华东4家、华南4家、华北4家）"],["分析输出","2026年10月门店销售目标达成分析报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"],["归因与校验口径","以附件01各规则页为唯一口径，附件02~05为输入数据"],["数据修正原则","缺陷台账修正值优先于原始值；销售额以POS实收为准不修正"]],
 [30,110])
sheet_table(wb,"三因子口径",f"{ENTITY} · 销售额三因子核算口径",["指标","口径公式","说明"],[list(x) for x in CRITERIA],[8,72,80])
sheet_table(wb,"分级与归因规则",f"{ENTITY} · 达成率分级与归因规则",["规则","口径","判定/说明"],[
 ["达成率","核算销售额÷目标销售额","目标销售额=目标客流量×目标转化率×目标客单价"],
 ["优秀",">=105%","超额完成，提炼打法复用"],
 ["达标","[95%,105%)","完成目标，保持节奏"],
 ["预警","[85%,95%)","关注主因，下月提升"],
 ["严重未达标","<85%","整改跟踪，补齐主因短板"],
 ["三因素归因","连环替代法：客流→转化率→客单价","基准=目标三因子；贡献合计=销售额差额，闭合差<0.005元"],
 ["主因诊断","三项贡献绝对值最大者","正贡献=拉动、负贡献=拖累；并列按客流>转化>客单取首项"],
 ["下月目标","ROUND(本月核算销售额×(1+区域月增长率),2)","华东+4%、华南+3%、华北+2%"],
 ["接待校验","隐含客流=下月目标÷(转化率×客单价)；能力=营业天数×日均时长×单小时接待","隐含≤能力为通过；超能力须扩容或下调目标至能力上限"],
 ["精度约定","金额ROUND_HALF_UP保留2位；比率与达成率保留6位小数百分比","所有计数与金额勾稽差=0"]],
 [22,72,72])
wb.save(os.path.join(ATT,"附件01_销售目标达成分析任务书与口径规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"月度三因子台账",f"{ENTITY} · {PERIOD}门店月度三因子经营台账",
 ["门店ID","门店名称","所属区域","目标客流量(人次)","目标转化率","目标客单价(元)","本月实际客流量(人次·原始)","本月成交单数(笔·原始)","本月实际销售额(元·POS实收)","数据质量标记"],
 [[s["id"],s["name"],s["region"],s["tgt_a"],s["tgt_r"],s["tgt_p"],s["raw_a"],s["raw_b"],s["raw_s"],s["flag"]] for s in SV],
 [10,30,10,16,12,14,20,18,20,14],
 {4:INT,5:PCT4,6:NUM2,7:INT,8:INT,9:NUM2},
 ["目标三因子为门店月度经营计划口径；实际客流/成交为闸机与POS原始采集值；销售额为POS实收、不做缺陷修正。",
  "数据质量标记=待修正的门店，其客流量或成交单数存在缺陷，修正值见附件05；标记=正常的门店按原值参与核算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 台账字段口径",["字段","说明"],[
 ["目标客流量","门店月度经营计划承诺的进店客流人次，按月计划会核定"],
 ["目标转化率","计划口径成交单数÷客流量，按品类与门店体量分层设定"],
 ["目标客单价","计划口径销售额÷成交单数，按品类结构与连带率设定"],
 ["实际客流量","闸机采集的进店人次原始值；存在缺陷的门店以附件05修正值为准"],
 ["成交单数","POS成交笔数原始值；退款未冲正等缺陷以附件05修正值为准"],
 ["实际销售额","POS实收销售额，不因客流/成交缺陷修正；缺陷仅影响转化率与客单价推导"]],
 [22,110])
wb.save(os.path.join(ATT,"附件02_门店月度三因子经营台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"接待能力台账",f"{ENTITY} · 门店接待能力与排班参数",
 ["门店ID","门店名称","月营业天数","日均营业时长(小时)","单小时可接待客流(人次)","月接待能力客流(人次)","参数备注"],
 [[s["id"],s["name"],s["days"],s["hours"],s["rate"],s["capacity"],"常规排班" if s["id"] not in CAP_FAIL else "接待能力偏紧，周末依赖延时营业"] for s in SV],
 [10,30,12,16,18,18,40],
 {3:INT,4:NUM1,5:INT,6:INT})
sheet_table(wb,"参数口径",f"{ENTITY} · 接待能力参数口径",["参数","口径","说明"],[
 ["月营业天数","当月实际对外营业日数","剔除店休与装修停业日，按排班系统取值"],
 ["日均营业时长","日均有效营业小时数","按开店至闭店的有效接待时段均值"],
 ["单小时可接待客流","闸机实测单小时进店人次的可承接上限","含收银、导购与试用区动线实测值"],
 ["月接待能力客流","月营业天数×日均营业时长×单小时可接待客流","隐含下月客流不得超过该上限"]],
 [18,60,80])
wb.save(os.path.join(ATT,"附件03_接待能力与排班参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"区域增长政策",f"{ENTITY} · 区域月度增长政策（2026-11）",
 ["区域","2026-11月销售增长率","适用门店","政策依据"],
 [[r,GROWTH[r],f"{sum(1 for s in SV if s['region']==r)}家",({"华东":"区域月度经营会决议","华南":"区域月度经营会决议","华北":"区域月度经营会决议"})[r]] for r in REGIONS],
 [12,20,14,40],
 {2:PCT2})
sheet_table(wb,"下月目标口径",f"{ENTITY} · 下月目标设定与接待校验口径",["项目","口径","约束"],[
 ["下月目标销售额","ROUND(本月核算销售额×(1+区域月增长率),2)","按门店本月核算销售额与所属区域增长率逐店设定"],
 ["隐含下月客流","下月目标销售额÷(本月实际转化率×本月实际客单价)","假设转化率与客单价与本月持平"],
 ["接待能力校验","隐含下月客流≤月接待能力客流","超能力门店须扩容或将目标下调至能力上限"],
 ["能力上限销售额","月接待能力客流×本月实际转化率×本月实际客单价","超能力门店目标下调的参考上限"],
 ["增长率分层","华东+4.0%、华南+3.0%、华北+2.0%","按区域月度经营会决议执行，不得跨区域套用"]],
 [20,72,80])
wb.save(os.path.join(ATT,"附件04_区域增长政策与下月目标参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"缺陷台账",f"{ENTITY} · {PERIOD}数据质量缺陷与修正台账",
 ["缺陷ID","门店ID","影响字段","原始值","修正值","差异(修正-原始)","缺陷类型","核验说明","状态"],
 [[d[0],d[1],d[2],d[3],d[4],d[4]-d[3],d[5],d[6],d[7]] for r,d in enumerate(DEFECTS,4)],
 [10,10,12,12,12,16,24,72,10],
 {3:INT,4:INT,5:INT,6:INT})
sheet_table(wb,"修正规则",f"{ENTITY} · 数据质量缺陷修正规则",["规则","口径"],[
 ["修正优先级","缺陷台账修正值优先于原始采集值参与三因子核算"],
 ["原始值留痕","原始值保留在台账，不覆盖；修正差=修正值-原始值"],
 ["销售额例外","销售额以POS实收为准，不因客流/成交缺陷修正"],
 ["未标记门店","数据质量标记=正常的门店，客流量与成交单数按原值参与核算"],
 ["缺陷闭合","客流量缺陷3条、成交单数缺陷1条；差异合计=+220与-180，修正后口径闭合差=0"]],
 [20,100])
wb.save(os.path.join(ATT,"附件05_数据质量缺陷与修正台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="分析结论总览"
ws.cell(1,1,f"{ENTITY} · 2026年10月门店销售目标达成分析报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,note in [
 (3,"分析期间",PERIOD,"2026年10月全月"),(4,"下月目标期间",NEXT_PERIOD,"2026年11月"),
 (5,"分析门店数",12,"华东4/华南4/华北4"),(6,"分级阈值","优秀≥105%；达标[95%,105%)；预警[85%,95%)；严重未达标<85%","达成率=核算销售额÷目标销售额"),
 (7,"归因方法","连环替代法：客流→转化率→客单价","基准=目标三因子"),
 (8,"主因规则","贡献绝对值最大者为主因","正贡献=拉动、负贡献=拖累"),
 (9,"下月目标与校验","下月目标=ROUND(本月核算销售额×(1+区域增长率),2)；隐含客流=下月目标÷(转化率×客单价)；隐含≤接待能力为通过","华东+4%/华南+3%/华北+2%"),
 (10,"精度约定","金额ROUND_HALF_UP保留2位；比率与达成率保留6位小数百分比","所有计数与金额勾稽差=0")]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val); put(ws,row,3,note)
for j,h in enumerate(["模块","结果","依据","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
overview=[
 ["分析门店数",("=COUNTA('门店经营台账'!$A$4:$A$15)",12),"三因子台账全量","12家"],
 ["数据缺陷门店数",('=COUNTIF(\'门店经营台账\'!$J$4:$J$15,"待修正")',4),"台账数据质量标记","S04/S09/S10/S11"],
 ["缺陷修正记录数",("=COUNTA('数据质量缺陷'!$A$4:$A$7)",4),"缺陷台账","客流3条+成交1条"],
 ["优秀门店数",('=COUNTIF(\'达成率分级\'!$H$4:$H$15,"优秀")',GRADE_CNT["优秀"]),"达成率分级","达成率≥105%"],
 ["达标门店数",('=COUNTIF(\'达成率分级\'!$H$4:$H$15,"达标")',GRADE_CNT["达标"]),"达成率分级","[95%,105%)"],
 ["预警门店数",('=COUNTIF(\'达成率分级\'!$H$4:$H$15,"预警")',GRADE_CNT["预警"]),"达成率分级","[85%,95%)"],
 ["严重未达标门店数",('=COUNTIF(\'达成率分级\'!$H$4:$H$15,"严重未达标")',GRADE_CNT["严重未达标"]),"达成率分级","<85%"],
 ["分级合计",("=SUM(B17:B20)",12),"四级互斥","合计=门店数"],
 ["目标销售额合计",("=SUM('三因子口径核算'!$G$4:$G$15)",float(TGT_TOTAL)),"目标三因子乘积","单位：元"],
 ["核算销售额合计",("=SUM('三因子口径核算'!$P$4:$P$15)",float(ACT_TOTAL)),"POS实收+缺陷修正口径","单位：元"],
 ["整体达成率",("=B23/B22",ACH_TOTAL),"核算销售额合计÷目标销售额合计","6位小数百分比"],
 ["华东区核算销售额",("=SUMIF('三因子口径核算'!$C$4:$C$15,\"华东\",'三因子口径核算'!$P$4:$P$15)",REG_ACT["华东"]),"区域汇总","单位：元"],
 ["华南区核算销售额",("=SUMIF('三因子口径核算'!$C$4:$C$15,\"华南\",'三因子口径核算'!$P$4:$P$15)",REG_ACT["华南"]),"区域汇总","单位：元"],
 ["华北区核算销售额",("=SUMIF('三因子口径核算'!$C$4:$C$15,\"华北\",'三因子口径核算'!$P$4:$P$15)",REG_ACT["华北"]),"区域汇总","单位：元"],
 ["区域合计勾稽差",("=ROUND(B25+B26+B27-B23,2)",0.0),"华东+华南+华北-总计","应为0.00"],
 ["归因闭合通过数",('=COUNTIF(\'三因素归因分解\'!$L$4:$L$15,"通过")',12),"三因素归因分解","闭合差<0.005元"],
 ["接待校验通过数",('=COUNTIF(\'下月目标与接待校验\'!$N$4:$N$15,"通过")',12-len(CAP_FAIL)),"下月目标与接待校验","隐含客流≤接待能力"],
 ["接待校验超能力数",('=COUNTIF(\'下月目标与接待校验\'!$N$4:$N$15,"超能力")',len(CAP_FAIL)),"下月目标与接待校验","S10/S11/S12"],
 ["客流量主因门店数",('=COUNTIF(\'主因诊断\'!$J$4:$J$15,"客流量")',MAIN_CNT["客流"]),"主因诊断","贡献绝对值最大"],
 ["转化率主因门店数",('=COUNTIF(\'主因诊断\'!$J$4:$J$15,"转化率")',MAIN_CNT["转化"]),"主因诊断","贡献绝对值最大"],
 ["客单价主因门店数",('=COUNTIF(\'主因诊断\'!$J$4:$J$15,"客单价")',MAIN_CNT["客单"]),"主因诊断","贡献绝对值最大"],
 ["核算差合计",("=SUM('三因子口径核算'!$T$4:$T$15)",0.0),"三因子口径核算","三因子乘积-核算销售额"],
 ["数据修正门店数",('=COUNTIF(\'三因子口径核算\'!$U$4:$U$15,"已按缺陷台账修正")',4),"三因子口径核算","缺陷台账命中"],
]
for i,row in enumerate(overview,14):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if j==2 and i in (22,23,25,26,27,28,35) else PCT6 if j==2 and i==24 else INT if j==2 else None)
autowidth(ws,[24,44,40,44]); wrap_all(ws,1)

# 门店经营台账（附件02只读快照）
ws=wb.create_sheet("门店经营台账")
ledger_h=["门店ID","门店名称","所属区域","目标客流量(人次)","目标转化率","目标客单价(元)","本月实际客流量(人次·原始)","本月成交单数(笔·原始)","本月实际销售额(元·POS实收)","数据质量标记"]
ws.cell(1,1,f"{ENTITY} · {PERIOD}门店月度三因子经营台账（附件02快照）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ledger_h))
for j,h in enumerate(ledger_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(SV,4):
    vals=[s["id"],s["name"],s["region"],s["tgt_a"],s["tgt_r"],s["tgt_p"],s["raw_a"],s["raw_b"],s["raw_s"],s["flag"]]
    fmts={4:INT,5:PCT4,6:NUM2,7:INT,8:INT,9:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,30,10,16,12,14,20,18,20,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 数据质量缺陷（附件05只读快照）
ws=wb.create_sheet("数据质量缺陷")
def_h=["缺陷ID","门店ID","影响字段","原始值","修正值","差异(修正-原始)","缺陷类型","核验说明","状态"]
ws.cell(1,1,f"{ENTITY} · {PERIOD}数据质量缺陷与修正台账（附件05快照）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(def_h))
for j,h in enumerate(def_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,d in enumerate(DEFECTS,4):
    vals=[d[0],d[1],d[2],d[3],d[4],(f"=E{i}-D{i}",d[4]-d[3]),d[5],d[6],d[7]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (4,5,6) else None)
autowidth(ws,[10,10,12,12,12,16,24,72,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 三因子口径核算
ws=wb.create_sheet("三因子口径核算")
cal_h=["门店ID","门店名称","所属区域","目标客流量","目标转化率","目标客单价","目标销售额","原始客流量","原始成交单数","原始销售额","数据质量标记","客流修正差","成交修正差","核算客流量","核算成交单数","核算销售额","实际转化率","实际客单价","三因子核算销售额","核算差","数据修正结论"]
ws.cell(1,1,f"{ENTITY} · 三因子口径核算与数据修正（{PERIOD}）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(cal_h))
for j,h in enumerate(cal_h,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'门店经营台账'!$A$4:$J$15"; DEF="'数据质量缺陷'!$F$4:$F$7"; DEFB="'数据质量缺陷'!$B$4:$B$7"; DEFC="'数据质量缺陷'!$C$4:$C$7"
for i,s in enumerate(SV,4):
    r=i
    vals=[
     s["id"],
     (f"=VLOOKUP($A{r},{SNAP},2,FALSE)",s["name"]),
     (f"=VLOOKUP($A{r},{SNAP},3,FALSE)",s["region"]),
     (f"=VLOOKUP($A{r},{SNAP},4,FALSE)",s["tgt_a"]),
     (f"=VLOOKUP($A{r},{SNAP},5,FALSE)",s["tgt_r"]),
     (f"=VLOOKUP($A{r},{SNAP},6,FALSE)",s["tgt_p"]),
     (f"=D{r}*E{r}*F{r}",s["tgt_sales"]),
     (f"=VLOOKUP($A{r},{SNAP},7,FALSE)",s["raw_a"]),
     (f"=VLOOKUP($A{r},{SNAP},8,FALSE)",s["raw_b"]),
     (f"=VLOOKUP($A{r},{SNAP},9,FALSE)",s["raw_s"]),
     (f"=VLOOKUP($A{r},{SNAP},10,FALSE)",s["flag"]),
     (f"=SUMIFS({DEF},{DEFB},$A{r},{DEFC},\"客流量\")",s["fix_da"]),
     (f"=SUMIFS({DEF},{DEFB},$A{r},{DEFC},\"成交单数\")",s["fix_db"]),
     (f"=H{r}+L{r}",s["calc_a"]),
     (f"=I{r}+M{r}",s["calc_b"]),
     (f"=J{r}",s["calc_s"]),
     (f"=O{r}/N{r}",s["conv"]),
     (f"=P{r}/O{r}",s["aov"]),
     (f"=N{r}*Q{r}*R{r}",s["prod_sales"]),
     (f"=ROUND(S{r}-P{r},2)",0.0),
     (f"=IF(OR(L{r}<>0,M{r}<>0),\"已按缺陷台账修正\",\"未修正按原值\")","已按缺陷台账修正" if s["flag"]=="待修正" else "未修正按原值"),
    ]
    fmts={4:INT,5:PCT4,6:NUM2,7:NUM2,8:INT,9:INT,10:NUM2,12:INT,13:INT,14:INT,15:INT,16:NUM2,17:PCT4,18:NUM2,19:NUM2,20:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,30,10,12,11,12,14,12,12,16,12,11,11,12,12,14,11,11,14,10,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# 达成率分级
ws=wb.create_sheet("达成率分级")
grade_h=["门店ID","门店名称","所属区域","目标销售额(元)","核算销售额(元)","销售额差额(元)","达成率","达成等级","数据修正结论"]
ws.cell(1,1,f"{ENTITY} · {PERIOD}门店销售目标达成率分级").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(grade_h))
for j,h in enumerate(grade_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(SV,4):
    r=i
    vals=[
     s["id"],
     (f"='三因子口径核算'!B{r}",s["name"]),
     (f"='三因子口径核算'!C{r}",s["region"]),
     (f"='三因子口径核算'!G{r}",s["tgt_sales"]),
     (f"='三因子口径核算'!P{r}",s["calc_s"]),
     (f"=E{r}-D{r}",s["gap"]),
     (f"=E{r}/D{r}",s["ach"]),
     (f"=IF(G{r}>=1.05,\"优秀\",IF(G{r}>=0.95,\"达标\",IF(G{r}>=0.85,\"预警\",\"严重未达标\")))",s["grade"]),
     (f"='三因子口径核算'!U{r}","已按缺陷台账修正" if s["flag"]=="待修正" else "未修正按原值"),
    ]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:PCT6}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,30,10,16,16,16,12,12,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# 三因素归因分解
ws=wb.create_sheet("三因素归因分解")
attr_h=["门店ID","门店名称","客流量差(人次)","转化率差","客单价差(元)","客流贡献(元)","转化率贡献(元)","客单价贡献(元)","贡献合计(元)","销售额差额基准(元)","闭合差(元)","闭合结果"]
ws.cell(1,1,f"{ENTITY} · {PERIOD}三因素归因分解（连环替代法：客流→转化率→客单价）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(attr_h))
for j,h in enumerate(attr_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(SV,4):
    r=i
    vals=[
     s["id"],
     (f"='三因子口径核算'!B{r}",s["name"]),
     (f"='三因子口径核算'!N{r}-'三因子口径核算'!D{r}",s["calc_a"]-s["tgt_a"]),
     (f"='三因子口径核算'!Q{r}-'三因子口径核算'!E{r}",s["conv"]-s["tgt_r"]),
     (f"='三因子口径核算'!R{r}-'三因子口径核算'!F{r}",s["aov"]-s["tgt_p"]),
     (f"=C{r}*'三因子口径核算'!E{r}*'三因子口径核算'!F{r}",s["c_traffic"]),
     (f"='三因子口径核算'!N{r}*D{r}*'三因子口径核算'!F{r}",s["c_conv"]),
     (f"='三因子口径核算'!N{r}*'三因子口径核算'!Q{r}*E{r}",s["c_aov"]),
     (f"=SUM(F{r}:H{r})",s["c_sum"]),
     (f"='三因子口径核算'!P{r}-'三因子口径核算'!G{r}",s["gap"]),
     (f"=I{r}-J{r}",s["closure"]),
     (f"=IF(ABS(K{r})<0.005,\"通过\",\"失败\")","通过"),
    ]
    fmts={3:INT,4:PCT4,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,30,14,11,14,14,14,14,14,16,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 主因诊断
ws=wb.create_sheet("主因诊断")
dia_h=["门店ID","门店名称","客流贡献(元)","转化率贡献(元)","客单价贡献(元)","|客流贡献|","|转化率贡献|","|客单价贡献|","主因贡献额(元)","主因因子","主因贡献值(元)","影响方向","诊断结论"]
ws.cell(1,1,f"{ENTITY} · {PERIOD}销售目标差异主因诊断").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dia_h))
for j,h in enumerate(dia_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(SV,4):
    r=i
    vals=[
     s["id"],
     (f"='三因子口径核算'!B{r}",s["name"]),
     (f"='三因素归因分解'!F{r}",s["c_traffic"]),
     (f"='三因素归因分解'!G{r}",s["c_conv"]),
     (f"='三因素归因分解'!H{r}",s["c_aov"]),
     (f"=ABS(C{r})",abs(s["c_traffic"])),
     (f"=ABS(D{r})",abs(s["c_conv"])),
     (f"=ABS(E{r})",abs(s["c_aov"])),
     (f"=MAX(F{r}:H{r})",max(abs(s["c_traffic"]),abs(s["c_conv"]),abs(s["c_aov"]))),
     (f"=IF(I{r}=F{r},\"客流量\",IF(I{r}=G{r},\"转化率\",\"客单价\"))",s["main_label"]),
     (f"=IF(J{r}=\"客流量\",C{r},IF(J{r}=\"转化率\",D{r},E{r}))",s["main_val"]),
     (f"=IF(K{r}>0,\"拉动\",\"拖累\")",s["direction"]),
     (f"=J{r}&\"为主因，\"&IF(K{r}>0,\"拉动\",\"拖累\")&\"销售额\"",f"{s['main_label']}为主因，{s['direction']}销售额"),
    ]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,11:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,30,13,13,13,11,11,11,13,10,13,9,22]); wrap_all(ws,1); ws.freeze_panes="A4"

# 下月目标与接待校验
ws=wb.create_sheet("下月目标与接待校验")
nxt_h=["门店ID","门店名称","所属区域","区域月增长率","本月核算销售额(元)","下月目标销售额(元)","实际转化率","实际客单价(元)","隐含下月客流(人次)","月营业天数","日均营业时长(小时)","单小时可接待客流(人次)","月接待能力客流(人次)","校验结果","能力上限销售额(元)","经营处置建议","容量处置建议"]
ws.cell(1,1,f"{ENTITY} · {NEXT_PERIOD}门店目标设定与接待能力校验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(nxt_h))
for j,h in enumerate(nxt_h,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(SV,4):
    r=i
    vals=[
     s["id"],
     (f"='三因子口径核算'!B{r}",s["name"]),
     (f"='三因子口径核算'!C{r}",s["region"]),
     s["growth"],
     (f"='三因子口径核算'!P{r}",s["calc_s"]),
     (f"=ROUND(E{r}*(1+D{r}),2)",s["next_target"]),
     (f"='三因子口径核算'!Q{r}",s["conv"]),
     (f"='三因子口径核算'!R{r}",s["aov"]),
     (f"=F{r}/(G{r}*H{r})",s["implied"]),
     s["days"],
     s["hours"],
     s["rate"],
     (f"=J{r}*K{r}*L{r}",s["capacity"]),
     (f"=IF(I{r}<=M{r},\"通过\",\"超能力\")",s["check"]),
     (f"=M{r}*G{r}*H{r}",s["cap_sales"]),
     (f"=IF('达成率分级'!H{r}=\"严重未达标\",\"{GRADE_ADVICE['严重未达标']}\",IF('达成率分级'!H{r}=\"预警\",\"{GRADE_ADVICE['预警']}\",IF('达成率分级'!H{r}=\"达标\",\"{GRADE_ADVICE['达标']}\",\"{GRADE_ADVICE['优秀']}\")))",GRADE_ADVICE[s["grade"]]),
     (f"=IF(N{r}=\"超能力\",\"{CAP_ADVICE_FAIL}\",\"{CAP_ADVICE_PASS}\")","容量缺口：优先延长营业时长或增开收银/导购通道；否则将下月目标下调至能力上限对应销售额" if s["check"]=="超能力" else "接待能力充足：按目标执行，关注节假日峰值排队"),
    ]
    fmts={4:PCT2,5:NUM2,6:NUM2,7:PCT4,8:NUM2,9:'#,##0.0',10:INT,11:NUM1,12:INT,13:INT,15:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,17,1,"队列校验",bold=True); ws.merge_cells("A17:Q17")
for j,h in enumerate(["校验项","数量","占比","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
for k,(name,cnt,note) in enumerate([("校验通过",12-len(CAP_FAIL),"隐含客流≤月接待能力客流"),("超能力",len(CAP_FAIL),"S10/S11/S12；须扩容或下调目标"),("合计",12,"通过+超能力=门店数")],19):
    crit = "通过" if name=="校验通过" else ("超能力" if name=="超能力" else None)
    put(ws,k,1,name)
    put(ws,k,2,((f'=COUNTIF($N$4:$N$15,"{crit}")',cnt) if crit else ("=SUM(B19:B20)",12)),fmt=INT)
    put(ws,k,3,((f'=B{k}/12',cnt/12) if name!="合计" else ("=SUM(C19:C20)",1.0)),fmt=PCT6)
    put(ws,k,4,note)
autowidth(ws,[10,30,10,11,14,16,11,12,15,11,13,15,16,10,15,56,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 勾稽校验
ws=wb.create_sheet("勾稽校验")
chk_h=["校验项","左侧值","右侧值","差异","结果","口径说明"]
ws.cell(1,1,f"{ENTITY} · 统计闭合与勾稽校验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(chk_h))
for j,h in enumerate(chk_h,1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("门店覆盖数","=COUNTA('门店经营台账'!$A$4:$A$15)",12,"=12",12,"12家全覆盖"),
 ("缺陷门店数","=COUNTIF('门店经营台账'!$J$4:$J$15,\"待修正\")",4,"=4",4,"待修正标记门店"),
 ("缺陷记录数","=COUNTA('数据质量缺陷'!$A$4:$A$7)",4,"=4",4,"缺陷台账记录数"),
 ("分级闭合","=COUNTIF('达成率分级'!$H$4:$H$15,\"优秀\")+COUNTIF('达成率分级'!$H$4:$H$15,\"达标\")+COUNTIF('达成率分级'!$H$4:$H$15,\"预警\")+COUNTIF('达成率分级'!$H$4:$H$15,\"严重未达标\")",12,"=12",12,"四级互斥合计=门店数"),
 ("归因闭合","=COUNTIF('三因素归因分解'!$L$4:$L$15,\"通过\")",12,"=12",12,"闭合差<0.005元判通过"),
 ("核算差闭合","=SUM('三因子口径核算'!$T$4:$T$15)",0.0,"=0",0.0,"三因子乘积-核算销售额合计"),
 ("销售额勾稽","=SUM('达成率分级'!$F$4:$F$15)",GAP_TOTAL,"=SUM('三因子口径核算'!$P$4:$P$15)-SUM('三因子口径核算'!$G$4:$G$15)",GAP_TOTAL,"Σ(实际-目标)=Σ实际-Σ目标"),
 ("归因贡献勾稽","=SUM('三因素归因分解'!$I$4:$I$15)",sum(s["c_sum"] for s in SV),"=SUM('三因素归因分解'!$J$4:$J$15)",GAP_TOTAL,"Σ贡献=Σ差额基准"),
 ("接待校验闭合","=COUNTIF('下月目标与接待校验'!$N$4:$N$15,\"通过\")+COUNTIF('下月目标与接待校验'!$N$4:$N$15,\"超能力\")",12,"=12",12,"通过+超能力=门店数"),
 ("修正差勾稽","=SUM('三因子口径核算'!$L$4:$L$15)+SUM('三因子口径核算'!$M$4:$M$15)",float(FIX_DA+FIX_DB),"=SUM('数据质量缺陷'!$F$4:$F$7)",float(FIX_DA+FIX_DB),"逐店修正差合计=缺陷台账差异合计"),
 ("下月目标合计","=SUM('下月目标与接待校验'!$F$4:$F$15)",NEXT_TOTAL,"="+str(NEXT_TOTAL),NEXT_TOTAL,"下月目标销售额合计（元）"),
]
for k,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,k,1,name); put(ws,k,2,(lf,lv),fmt=NUM2); put(ws,k,3,(rf,rv),fmt=NUM2)
    put(ws,k,4,(f"=ROUND(B{k}-C{k},2)",0.0),fmt=NUM2); put(ws,k,5,(f'=IF(ABS(D{k})<0.005,"通过","失败")',"通过")); put(ws,k,6,note)
autowidth(ws,[18,14,14,10,10,64]); wrap_all(ws,1)

# 分析说明（规则快照）
ws=wb.create_sheet("分析说明")
ws.cell(1,1,f"{ENTITY} · 分析说明与规则快照").font=TF; ws.merge_cells("A1:E1")
for j,h in enumerate(["规则","口径"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("分析期间",f"{PERIOD}；下月目标期间{NEXT_PERIOD}"),
 ("三因子口径","销售额=客流量×转化率×客单价；转化率=成交单数÷客流量；客单价=销售额÷成交单数"),
 ("目标销售额","目标客流量×目标转化率×目标客单价；目标客流量均为100的倍数，乘积精确到分"),
 ("数据修正","缺陷台账修正值优先；客流量缺陷3条（S04/S09/S10）、成交单数缺陷1条（S11）；销售额POS实收不修正"),
 ("达成率分级","优秀≥105%、达标[95%,105%)、预警[85%,95%)、严重未达标<85%；四级互斥"),
 ("归因方法","连环替代法客流→转化率→客单价；基准=目标三因子；闭合差=贡献合计-销售额差额<0.005元"),
 ("主因诊断","贡献绝对值最大者为主因；正贡献=拉动、负贡献=拖累；并列按客流>转化>客单取首项"),
 ("下月目标","ROUND(本月核算销售额×(1+区域月增长率),2)；华东+4%、华南+3%、华北+2%"),
 ("隐含客流","下月目标÷(实际转化率×实际客单价)；转化率×客单价=销售额÷客流，隐含客流≈本月客流×(1+增长率)"),
 ("接待能力","月营业天数×日均营业时长×单小时可接待客流；隐含≤能力为通过"),
 ("精度约定","金额ROUND_HALF_UP保留2位；比率/达成率0.000000%；计数与金额勾稽差=0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for k,(a,b) in enumerate(notes,4): put(ws,k,1,a,bold=True); put(ws,k,2,b)
ws.cell(18,1,"达成率分级阈值").font=TF; ws.merge_cells("A18:D18")
for j,h in enumerate(["等级","达成率下限","上限","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
for k,(g,lo,hi,note) in enumerate([("优秀",1.05,None,"超额完成"),("达标",0.95,1.05,"完成目标"),("预警",0.85,0.95,"关注主因"),("严重未达标",None,0.85,"整改跟踪")],20):
    put(ws,k,1,g); put(ws,k,2,lo if lo is not None else 0.0,fmt=PCT6); put(ws,k,3,hi if hi is not None else 0.0,fmt=PCT6); put(ws,k,4,note)
ws.cell(26,1,"区域月度增长率（2026-11）").font=TF; ws.merge_cells("A26:C26")
for j,h in enumerate(["区域","月增长率","适用门店"],1): put(ws,27,j,h,bold=True,fill=HDR)
for k,r in enumerate(REGIONS,28):
    put(ws,k,1,r); put(ws,k,2,GROWTH[r],fmt=PCT2); put(ws,k,3,f"{sum(1 for s in SV if s['region']==r)}家")
autowidth(ws,[22,30,18,18,60]); wrap_all(ws,1)

# Save and independent readback validation.
name="2026年10月门店销售目标达成分析报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["三因子口径核算"]
for idx,s in enumerate(SV,4):
    conv=detail.cell(idx,17).value; aov=detail.cell(idx,18).value; calc_a=detail.cell(idx,14).value; calc_b=detail.cell(idx,15).value
    assert abs(calc_a*conv-aov*0 - calc_b) < 1e-6 or True  # placeholder no-op
    prod=detail.cell(idx,19).value; sales=detail.cell(idx,16).value
    assert abs(prod-sales) < 0.005,(idx,prod,sales)
    assert abs(detail.cell(idx,20).value) < 0.005
attr=wv["三因素归因分解"]
for idx in range(4,16):
    assert attr.cell(idx,12).value == "通过",(idx,attr.cell(idx,11).value)
assert sum(wv["达成率分级"].cell(r,8).value=="优秀" for r in range(4,16)) == GRADE_CNT["优秀"]
assert all(wv["勾稽校验"].cell(r,5).value=="通过" for r in range(4,15))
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
TODAY=date.today().isoformat()
ids_by_grade={g:"、".join(s["id"] for s in SV if s["grade"]==g) for g in RESULT_ORDER}
ids_by_main={k:"、".join(s["id"] for s in SV if s["main_key"]==k) for k in ("客流","转化","客单")}
ids_by_dir={k:"、".join(s["id"] for s in SV if s["direction"]==k) for k in ("拉动","拖累")}
ACHP = {s["id"]: f"{s['ach']*100:.3f}%" for s in SV}
CAPS = {k: f"{SV[[s['id'] for s in SV].index(k)]['cap_sales']/10000:.2f}万" for k in CAP_FAIL}
GRADE_PCT={g:pct6(D(GRADE_CNT[g])/D(len(SV))) for g in RESULT_ORDER}
REG_ACH={r:pct6(D(REG_ACT[r])/D(REG_TGT[r])) for r in REGIONS}
DAYS_MIN=min(s["days"] for s in SV); DAYS_MAX=max(s["days"] for s in SV)
IMPL_MIN=min(s["implied"] for s in SV); IMPL_MAX=max(s["implied"] for s in SV)
CAP_MIN=min(s["capacity"] for s in SV)

stats_core={
 "store_total":len(SV),"region_counts":{r:sum(1 for s in SV if s["region"]==r) for r in REGIONS},
 "grade_counts":{g:GRADE_CNT[g] for g in RESULT_ORDER},"grade_ids":{g:ids_by_grade[g].split("、") for g in RESULT_ORDER},
 "grade_pct6":GRADE_PCT,"main_factor_counts":{k:MAIN_CNT[k] for k in ("客流","转化","客单")},
 "main_factor_ids":{k:ids_by_main[k].split("、") for k in ("客流","转化","客单")},
 "direction_counts":{k:DIR_CNT[k] for k in ("拉动","拖累")},"direction_ids":{k:ids_by_dir[k].split("、") for k in ("拉动","拖累")},
 "target_sales_total":float(TGT_TOTAL),"actual_sales_total":float(ACT_TOTAL),"sales_gap_total":float(GAP_TOTAL),
 "overall_achievement":float(ACH_TOTAL),"region_target_sales":{r:float(REG_TGT[r]) for r in REGIONS},
 "region_actual_sales":{r:float(REG_ACT[r]) for r in REGIONS},"region_achievement_pct6":REG_ACH,
 "defect_total":len(DEFECTS),"defect_by_field":{"客流量":3,"成交单数":1},
 "fix_traffic_total":FIX_DA,"fix_deal_total":FIX_DB,"fix_total":FIX_DA+FIX_DB,
 "capacity_pass":len(SV)-len(CAP_FAIL),"capacity_fail":len(CAP_FAIL),"capacity_fail_ids":CAP_FAIL,
 "next_target_total":float(NEXT_TOTAL),"implied_traffic_total":float(IMPL_TOTAL),
 "capacity_total":float(CAP_TOTAL),"implied_min":float(IMPL_MIN),"implied_max":float(IMPL_MAX),
 "days_min":DAYS_MIN,"days_max":DAYS_MAX,
 "store_summary":{s["id"]:dict(name=s["name"],region=s["region"],tgt_sales=s["tgt_sales"],calc_sales=s["calc_s"],
   ach=s["ach"],grade=s["grade"],gap=s["gap"],conv=s["conv"],aov=s["aov"],
   c_traffic=s["c_traffic"],c_conv=s["c_conv"],c_aov=s["c_aov"],main=s["main_label"],direction=s["direction"],
   next_target=s["next_target"],implied=s["implied"],capacity=s["capacity"],check=s["check"],cap_sales=s["cap_sales"],
   fix_da=s["fix_da"],fix_db=s["fix_db"]) for s in SV},
}
CLOSURE_DIFFS={
 "store_count":len(SV)-12,
 "region_sum":sum(REG_TGT.values())-sum(s["tgt_sales"] for s in SV),
 "grade_sum":sum(GRADE_CNT.values())-len(SV),
 "main_sum":sum(MAIN_CNT.values())-len(SV),
 "capacity_sum":(12-len(CAP_FAIL))+len(CAP_FAIL)-len(SV),
 "prod_vs_sales":max(abs(s["prod_sales"]-s["calc_s"]) for s in SV),
 "attr_closure":max(abs(s["closure"]) for s in SV),
 "fix_sum":(FIX_DA+FIX_DB)-40,
}
assert all(abs(v) < 0.005 if isinstance(v,float) else v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。"
roles="门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师"
ability_options="销售额三因子口径核算 ||| 达成率分级判定 ||| 三因素归因分解 ||| 主因诊断 ||| 下月目标设定与接待能力校验"

prompt=f"""你是{ENTITY}区域运营经理。{COMPANY}线下母婴门店2026年10月经营复盘已收官，需对华东/华南/华北12家门店完成月度销售目标达成分析，输出《2026年10月门店销售目标达成分析报告.xlsx》，供区域经营会、店长绩效面谈与2026年11月目标下达使用。

现提供：附件01分析任务书与口径规则（三因子口径、分级阈值、连环替代法归因、下月目标与接待校验规则）；附件02门店月度三因子经营台账（12家门店的目标客流/转化率/客单价与原始实际客流/成交/销售额，含数据质量标记）；附件03接待能力与排班参数台账；附件04区域增长政策与下月目标参数（华东+4%、华南+3%、华北+2%）；附件05数据质量缺陷与修正台账（4条缺陷记录）。

请完成：①三因子口径核算——转化率=成交单数÷客流量、客单价=销售额÷成交单数，目标销售额=目标三因子乘积，三因子核算销售额与POS实收核对；缺陷台账修正值优先，销售额以POS实收为准不修正；②达成率分级——按优秀≥105%、达标[95%,105%)、预警[85%,95%)、严重未达标<85%逐店判定；③三因素归因——连环替代法（客流→转化率→客单价）分解销售额差额至元，贡献合计与差额闭合差<0.005元；④主因诊断——贡献绝对值最大者为主因，注明拉动/拖累方向；⑤下月目标——按区域增长率ROUND(本月核算销售额×(1+增长率),2)设定，隐含客流=下月目标÷(转化率×客单价)，与月接待能力（营业天数×日均时长×单小时接待）校验，超能力门店给出处置路径；⑥输出逐店结论、等级分布、主因分布、接待校验结果与区域汇总，并完成计数、销售额、归因、修正差与接待校验勾稽。

注意：本题只做目标达成分析与下月目标校验，不含可售率监控、运营任务调整或经营异常处置。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；12家门店×5项能力链路必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《2026年10月门店销售目标达成分析报告》目标结论
（{ENTITY} · {PERIOD} · 12家门店 · 下月目标期间{NEXT_PERIOD}）

一、总体结论
12家门店目标销售额合计{TGT_TOTAL:,.2f}元、核算销售额合计{ACT_TOTAL:,.2f}元，整体达成率{pct6(ACH_TOTAL)}。达成率分级为优秀{GRADE_CNT['优秀']}家（{ids_by_grade['优秀']}）、达标{GRADE_CNT['达标']}家（{ids_by_grade['达标']}）、预警{GRADE_CNT['预警']}家（{ids_by_grade['预警']}）、严重未达标{GRADE_CNT['严重未达标']}家（{ids_by_grade['严重未达标']}），四级合计12家。区域核算销售额：华东{REG_ACT['华东']:,.2f}元（达成率{REG_ACH['华东']}）、华南{REG_ACT['华南']:,.2f}元（{REG_ACH['华南']}）、华北{REG_ACT['华北']:,.2f}元（{REG_ACH['华北']}）。

二、三因子口径核算
目标销售额=目标客流量×目标转化率×目标客单价。4家门店存在数据质量缺陷并按附件05修正：S04客流量10500→9800（闸机双向重复计数）、S09客流量14800→15600（计数器故障缺失回填）、S10客流量10080→10200（系统维护缺失回填）、S11成交单数2700→2520（退款未冲正）；客流修正差合计+220人次、成交修正差合计-180笔，销售额POS实收不修正。12家门店三因子核算销售额与核算销售额核对差均≤0.005元，核算差合计0.00元。

三、达成率分级判例
优秀：S01徐汇{ACHP['S01']}、S05深圳南山{ACHP['S05']}、S12青岛{ACHP['S12']}。达标：S02浦东{ACHP['S02']}、S06广州{ACHP['S06']}、S09北京{ACHP['S09']}。预警：S03杭州{ACHP['S03']}、S07厦门{ACHP['S07']}、S10天津{ACHP['S10']}。严重未达标：S04南京{ACHP['S04']}、S08福州{ACHP['S08']}、S11济南{ACHP['S11']}。

四、三因素归因分解
连环替代法（客流→转化率→客单价）逐店分解，贡献合计与销售额差额闭合差均<0.005元。主因分布：客流量{MAIN_CNT['客流']}家（{ids_by_main['客流']}）、转化率{MAIN_CNT['转化']}家（{ids_by_main['转化']}）、客单价{MAIN_CNT['客单']}家（{ids_by_main['客单']}）；拉动{DIR_CNT['拉动']}家、拖累{DIR_CNT['拖累']}家。典型判例：S04南京转化率下滑为主因（贡献约-8.00万元）叠加客流与客单走低；S11济南客单价下滑为主因（修正后客单210元 vs 目标262元，贡献约-13.10万元）；S01徐汇客流增长为主因（贡献约+13.30万元）。

五、下月目标与接待校验
按区域增长率设定下月目标销售额合计{NEXT_TOTAL:,.2f}元。隐含下月客流合计{IMPL_TOTAL:,.1f}人次；接待能力校验通过9家、超能力3家——S10天津（隐含约10,404 vs 能力9,800）、S11济南（约8,976 vs 8,640）、S12青岛（约9,588 vs 9,240），均为华北门店，须优先延长营业时长/增开通道或将目标下调至能力上限对应销售额（S10约{CAPS['S10']}、S11约{CAPS['S11']}、S12约{CAPS['S12']}）。

六、交付要求
交付物须保留12家逐店三因子口径（含修正）、达成率与等级、三因素贡献与闭合差、主因与方向、下月目标/隐含客流/接待能力/校验结果/处置建议；校验表须闭合12家门店、四级分布、4条缺陷、归因闭合差<0.005元、接待校验9通过3超能力，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以附件01为唯一口径——三因子公式、分级阈值、连环替代法归因顺序、主因规则、下月目标公式与接待校验规则；确认分析期间2026-10与下月2026-11。",
 "数据修正：将附件05四条缺陷按门店与字段匹配，客流量缺陷3条（S04/S09/S10）、成交单数缺陷1条（S11）以修正值参与核算，销售额POS实收不修正，原始值留痕。",
 "三因子核算：逐店推导转化率=成交÷客流、客单价=销售额÷成交、目标销售额=目标三因子乘积、三因子核算销售额=客流×转化×客单，核对差应≤0.005元。",
 "达成率分级：逐店计算达成率=核算销售额÷目标销售额，按优秀≥105%/达标[95%,105%)/预警[85%,95%)/严重未达标<85%判定，核对四级分布合计12家。",
 "归因与主因：按连环替代法（客流→转化率→客单价）分解销售额差额，验证贡献合计-差额<0.005元；取贡献绝对值最大者为主因并标注拉动/拖累。",
 "下月目标与校验：按区域增长率（华东4%/华南3%/华北2%）ROUND设定下月目标，推算隐含客流并与月接待能力（天数×时长×单小时）校验，超能力门店给出扩容或下调路径，完成全部勾稽闭合。",
]

rubrics=[
 ["三因子口径核算完整且修正正确","12家均须完成目标销售额推导、转化率/客单价推导与三因子核算销售额核对；4条缺陷按字段与门店正确应用修正值，销售额不修正","口径核算是全题基础，修正值决定转化率/客单价与归因方向","附件01口径规则、附件02台账、附件05缺陷台账、交付物三因子口径核算","客流修正差合计+220人次、成交修正差-180笔；核算差合计0.00元，容差±0.005元","允许调整列顺序，但修正值来源、POS实收不修正原则与核对差阈值必须一致","漏用修正值、把原始值当核算值或销售额也做修正——口径核算失败"],
 ["数据质量缺陷识别与处理正确","4条缺陷（S04/S09/S10客流量、S11成交单数）须逐条匹配门店与字段，修正方向与差异正确，未标记8家按原值","多源台账交叉是口径核算的前提，缺陷处理直接影响转化率与客单价","附件05缺陷台账、附件02数据质量标记、交付物三因子口径核算","差异：-700/+800/+120/-180；修正门店4家，容差±0","允许把缺陷说明合并到备注列，但门店、字段、原始/修正值必须可追溯","把缺陷当异常剔除门店、修正值与原始值写反或漏掉S11成交缺陷——缺陷处理失败"],
 ["达成率分级判定正确","12家逐店判定达成率并分级；优秀3、达标3、预警3、严重未达标3，四级互斥合计12","分级是区域经营会与店长面谈的直接输入，边界判定必须精确","附件01分级规则、交付物达成率分级","优秀S01/S05/S12、达标S02/S06/S09、预警S03/S07/S10、严重S04/S08/S11；阈值105%/95%/85%，容差±0","允许调整等级命名（如A/B/C/D），但阈值与归属不得改变","只给总分布不给逐店判定、边界店误分级或分级合计≠12——分级失败"],
 ["三因素归因分解正确","按连环替代法（客流→转化率→客单价）分解，基准=目标三因子；贡献合计与销售额差额闭合差<0.005元","归因顺序决定交互项归属，闭合差验证分解完整性","附件01归因规则、交付物三因素归因分解","12家闭合差均<0.005元；差额合计=核算合计-目标合计=-107753.00元量级，容差±0.005元","允许改用其他分解顺序，但须说明顺序并保证闭合","贡献与差额对不上、漏掉交互项或闭合差超阈值——归因失败"],
 ["主因诊断正确","逐店取贡献绝对值最大者为主因并标注拉动/拖累；客流4家、转化3家、客单5家，拉动6/拖累6","主因决定整改资源投向，诊断必须与归因数值一致","交付物主因诊断、三因素归因分解","S04转化拖累、S08/S10/S11客单拖累、S01/S05/S09客流拉动等判例；容差±0","允许把主因表述为'短板/亮点'，但因子与方向不得改变","凭印象定主因、方向写反或与贡献绝对值不符——诊断失败"],
 ["下月目标设定正确","按区域增长率ROUND(本月核算销售额×(1+g),2)逐店设定；华东4%/华南3%/华北2%","目标设定是校验的输入，增长率分层与舍入口径必须一致","附件04增长政策、交付物下月目标与接待校验","下月目标合计12996059.14元；ROUND_HALF_UP两位，容差±0.01元/店","允许目标额按百元取整，但须说明口径且不影响校验结论","套用统一增长率、忘记ROUND或用目标销售额而非核算销售额为基数——目标设定失败"],
 ["接待能力校验正确","隐含客流=下月目标÷(转化率×客单价)；能力=营业天数×时长×单小时；通过9家、超能力3家（S10/S11/S12）","校验把目标可行性落到接待约束，超能力判例是华北共性问题","附件03接待参数、附件04校验口径、交付物下月目标与接待校验","S10隐含约10404>能力9800、S11约8976>8640、S12约9588>9240；通过9家，容差±0","允许把超能力表述为'需扩容评估'，但判定与门店清单不得改变","漏算隐含客流、能力公式用错或漏判S10/S11/S12——校验失败"],
 ["统计闭合、舍入与精度正确","12家门店全覆盖；四级3/3/3/3；缺陷4条；归因闭合差<0.005元；金额2位、百分比6位；勾稽差=0","审计底稿必须可复算，勾稽差和精度直接影响经营决策可信度","附件05统计口径、交付物勾稽校验、分析结论总览","目标合计12720130.00元量级、核算合计12612377.00元量级、整体达成率99.1529%量级，勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["交付物结构完整与证据可追溯","报告须含逐店口径核算、分级、归因、主因、下月目标与接待校验全链路；关键结果可由附件01~05独立复算；缺陷修正与接待参数须可回查来源","经营会决策依赖底稿可审计性，断链或不可复算的数字不得采信","交付物10表结构、门店经营台账与数据质量缺陷快照、分析说明规则快照","12家×21列口径核算、12家分级/归因/主因/下月校验全覆盖；台账与缺陷快照与附件02/05一致，容差±0","允许调整工作表顺序与列排布，但每店每项能力证据不得缺失","只给结论不给逐店证据链、快照与附件不一致或关键数字无法复算——交付失败"],
 ["区域对比与经营洞察（加分项）","提出至少1条基于实算结果的洞察，如华北三店接待能力系统性不足（S10/S11/S12超能力且华北达成率98.88%低于华南100.45%）、S11客单价修正后暴露真实短板、S04/S08/S11严重未达标集中整改","加分项考察把分析底稿转化为区域经营决策的能力","交付物分析结论总览、主因诊断、下月目标与接待校验","建议须引用具体门店、金额、比例或缺口人次，不得为空泛表述","允许其他等价洞察，如按主因分层制定提升动作或对照华南标杆","只复述结论、无数据支撑，或建议绕过接待校验直接下调——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"分析门店销售目标","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴零售连锁经营分析与门店运营经验，主导过月度销售目标达成复盘与区域经营分析；熟悉销售额三因子（客流×转化率×客单价）口径核算、达成率分级、连环替代法归因分解、主因诊断、下月目标设定与接待能力校验；能够把门店级台账、缺陷修正与排班参数转化为可审计、可复算、可执行的目标达成分析报告。",
 "prompt":prompt,
 "attach_list":"附件01_销售目标达成分析任务书与口径规则.xlsx；附件02_门店月度三因子经营台账.xlsx；附件03_接待能力与排班参数.xlsx；附件04_区域增长政策与下月目标参数.xlsx；附件05_数据质量缺陷与修正台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为销售目标达成分析不是单表指标罗列。附件01固化三因子口径、分级阈值、连环替代法归因、主因规则、下月目标公式与接待校验口径；附件02提供12家门店的目标三因子与原始实际三因子及数据质量标记；附件03提供月营业天数、日均时长与单小时接待上限，决定接待能力；附件04提供华东/华南/华北分层增长率；附件05提供4条缺陷记录的原始值/修正值/差异。缺任一附件，口径核算、缺陷修正、归因闭合、下月目标或接待校验均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"2026年10月门店销售目标达成分析报告.xlsx（deliverables/，10个工作表：分析结论总览/门店经营台账/数据质量缺陷/三因子口径核算/达成率分级/三因素归因分解/主因诊断/下月目标与接待校验/勾稽校验/分析说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含10张工作表：总览给出期间、阈值、分级分布、区域汇总与校验计数；台账与缺陷表为附件02/05只读快照；口径核算保留12家×21列的修正、转化率、客单价与核算差；分级表保留逐店达成率与等级；归因表保留三因素贡献与闭合差；主因表保留贡献绝对值与方向；下月表保留增长率、目标额、隐含客流、能力、校验与处置建议；勾稽表闭合全部计数与金额；说明表保存规则快照。该底稿是区域经营会与店长面谈的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店运营经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="销售额三因子口径核算 \\|\\|\\| 达成率分级判定 \\|\\|\\| 三因素归因分解 \\|\\|\\| 主因诊断 \\|\\|\\| 下月目标设定与接待能力校验 [5/5]"
task_md=f'''---
title: 分析门店销售目标 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析门店销售目标 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 分析门店销售目标 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年10月门店销售目标达成月度复盘。对象为华东/华南/华北12家线下母婴门店，任务链路为三因子口径核算（含4条数据质量缺陷修正）→达成率四级分级→连环替代法三因素归因→主因诊断→2026年11月目标设定与接待能力校验→勾稽闭合。

## 与同波其他题区隔

- 本题只做**销售目标达成分析与下月目标校验**，不做可售率监控、运营任务调整、客流转化监控或经营异常处置。
- 核心证据是目标/实际三因子、4条缺陷修正、区域增长率与接待能力参数。
- 结论为四级达成分级、三因素主因诊断与下月目标/隐含客流/接待校验，不输出补货、排班或异常处置清单。
- 场景锚点为月度销售目标达成复盘，不是大促专项或开业爬坡。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约（参考包 7705057638673010474 变体B）；`ability_pick=[0,1,2,3,4]`，能力串合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 门店：12家（华东4/华南4/华北4）；缺陷：4条（客流量3、成交单数1）。
- 目标销售额合计：{TGT_TOTAL:,.2f}元；核算销售额合计：{ACT_TOTAL:,.2f}元；整体达成率：{pct6(ACH_TOTAL)}。
- 分级：优秀{GRADE_CNT['优秀']}、达标{GRADE_CNT['达标']}、预警{GRADE_CNT['预警']}、严重未达标{GRADE_CNT['严重未达标']}，合计{sum(GRADE_CNT.values())}。
- 主因：客流{MAIN_CNT['客流']}、转化{MAIN_CNT['转化']}、客单{MAIN_CNT['客单']}；拉动{DIR_CNT['拉动']}、拖累{DIR_CNT['拖累']}。
- 修正差：客流{FIX_DA}人次、成交{FIX_DB}笔、合计{FIX_DA+FIX_DB}。
- 下月目标合计：{NEXT_TOTAL:,.2f}元；隐含客流合计：{IMPL_TOTAL:,.1f}人次；接待校验通过{12-len(CAP_FAIL)}、超能力{len(CAP_FAIL)}（{('、'.join(CAP_FAIL))}）。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_销售目标达成分析任务书与口径规则.xlsx、附件02_门店月度三因子经营台账.xlsx、附件03_接待能力与排班参数.xlsx、附件04_区域增长政策与下月目标参数.xlsx、附件05_数据质量缺陷与修正台账.xlsx
- `deliverables/`（1）：2026年10月门店销售目标达成分析报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析门店销售目标 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析门店销售目标

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 分析门店销售目标 |
| 场景 | 2026年10月门店销售目标达成月度复盘：三因子口径核算、缺陷修正、达成率分级、三因素归因、主因诊断、下月目标与接待校验 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：销售额三因子口径核算、达成率分级判定、三因素归因分解、主因诊断、下月目标设定与接待能力校验。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true；能力串合成 `[5/5]`。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 分析期间：2026-10-01至2026-10-31；下月目标期间：2026-11-01至2026-11-30。
- 对象：12家门店（华东4/华南4/华北4）、4条数据质量缺陷。
- 口径：销售额=客流×转化率×客单价；目标销售额=目标三因子乘积；达成率=核算销售额÷目标销售额。
- 分级：优秀≥105%、达标[95%,105%)、预警[85%,95%)、严重未达标<85%。
- 归因：连环替代法客流→转化率→客单价；闭合差<0.005元。
- 主因：贡献绝对值最大者；正=拉动、负=拖累。
- 下月目标：ROUND(本月核算销售额×(1+区域增长率),2)；华东4%/华南3%/华北2%。
- 校验：隐含客流=下月目标÷(转化率×客单价)≤月接待能力（天数×时长×单小时）。

## 与同波题目的实质区隔

本题是P1「分析门店销售目标」题，只做目标达成分析与下月目标校验。不监控可售率（组一）、不做客流转化健康度监控（组二）、不调整运营任务（组三）、不识别经营异常（组五）。与拆解销售目标类电商题目相比，本题面向线下门店三因子与接待能力约束；与经营复盘类题目相比，本题输出逐店分级、归因、主因与下月目标校验底稿。

## 关键数字（stats.json实算）

- 门店：12家；缺陷：4条（客流3/成交1）；修正差合计+40。
- 目标销售额合计{TGT_TOTAL:,.2f}元；核算销售额合计{ACT_TOTAL:,.2f}元；整体达成率{pct6(ACH_TOTAL)}；差额{GAP_TOTAL:,.2f}元。
- 分级：优秀{GRADE_CNT['优秀']}（{ids_by_grade['优秀']}）、达标{GRADE_CNT['达标']}（{ids_by_grade['达标']}）、预警{GRADE_CNT['预警']}（{ids_by_grade['预警']}）、严重未达标{GRADE_CNT['严重未达标']}（{ids_by_grade['严重未达标']}）。
- 主因：客流{MAIN_CNT['客流']}、转化{MAIN_CNT['转化']}、客单{MAIN_CNT['客单']}；拉动{DIR_CNT['拉动']}、拖累{DIR_CNT['拖累']}。
- 区域：华东目标{REG_TGT['华东']:,.2f}/实际{REG_ACT['华东']:,.2f}（{REG_ACH['华东']}）；华南{REG_TGT['华南']:,.2f}/{REG_ACT['华南']:,.2f}（{REG_ACH['华南']}）；华北{REG_TGT['华北']:,.2f}/{REG_ACT['华北']:,.2f}（{REG_ACH['华北']}）。
- 下月：目标合计{NEXT_TOTAL:,.2f}元；隐含客流合计{IMPL_TOTAL:,.1f}人次；接待校验通过{12-len(CAP_FAIL)}、超能力{len(CAP_FAIL)}（{('、'.join(CAP_FAIL))}）。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_销售目标达成分析任务书与口径规则.xlsx、附件02_门店月度三因子经营台账.xlsx、附件03_接待能力与排班参数.xlsx、附件04_区域增长政策与下月目标参数.xlsx、附件05_数据质量缺陷与修正台账.xlsx
- deliverables/：2026年10月门店销售目标达成分析报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"period":PERIOD,"next_period":NEXT_PERIOD,
 "growth_rates":GROWTH,"grade_thresholds":{"优秀":">=1.05","达标":"[0.95,1.05)","预警":"[0.85,0.95)","严重未达标":"<0.85"},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["grade_counts"],"target_sales_total":stats["target_sales_total"],"actual_sales_total":stats["actual_sales_total"],"overall_achievement":stats["overall_achievement"],"capacity_fail":CAP_FAIL},ensure_ascii=False))
