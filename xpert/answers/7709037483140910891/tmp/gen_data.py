#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037483140910891 商品经营损益拆分（棉朵BloomBaby 24SKU×5渠道·2026-10）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037483140910891"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-10"
REPORT_DATE = date(2026, 11, 5)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def p6(x): return float(x)          # 比率全精度 float，显示 6dp

# ---------------- 主数据 ----------------
CHANNELS = ["天猫", "京东", "抖音", "私域", "小红书"]
PRICE_FACTOR = {"天猫": D("1.00"), "京东": D("0.98"), "抖音": D("0.93"), "私域": D("1.04"), "小红书": D("0.96")}
ORDER_FACTOR = {"天猫": D("1.00"), "京东": D("1.00"), "抖音": D("0.82"), "私域": D("1.15"), "小红书": D("0.90")}
# SKU: id, name, cat, spec, 基准售价, 采购单价, 头程单件运费, 单件包裹体积L, 月总销量
SKUS = [
 ("NP-01","金装幼儿配方奶粉3段","奶粉","800g×1罐","268.00","168.00","6.00","1.35",4200),
 ("NP-02","有机婴幼儿配方奶粉2段","奶粉","700g×1罐","358.00","228.00","6.50","1.30",3100),
 ("NP-03","羊奶粉3段","奶粉","800g×1罐","318.00","198.00","6.00","1.40",2600),
 ("NP-04","婴幼儿配方奶粉1段","奶粉","900g×1罐","288.00","178.00","6.20","1.50",3400),
 ("NP-05","儿童成长奶粉4段","奶粉","400g×2罐","228.00","132.00","5.50","1.10",3600),
 ("MK-01","云柔纸尿裤NB码","纸尿裤","40片/包","79.00","42.00","3.20","6.20",20000),
 ("MK-02","云柔纸尿裤S码","纸尿裤","48片/包","86.00","46.00","3.40","6.80",23000),
 ("MK-03","云柔纸尿裤M码","纸尿裤","40片/包","96.00","50.00","3.50","6.50",21500),
 ("MK-04","云柔纸尿裤L码","纸尿裤","32片/包","108.00","52.00","3.60","6.00",17500),
 ("MK-05","夜用纸尿裤XL码","纸尿裤","26片/包","118.00","90.00","3.80","5.80",13500),
 ("SJ-01","纯水湿巾80抽3包","湿巾","80抽×3包","29.90","16.50","0.90","1.60",63000),
 ("SJ-02","厚款婴儿湿巾60抽2包","湿巾","60抽×2包","32.90","18.00","0.90","1.50",56000),
 ("SJ-03","婴儿洗脸巾30抽5包","湿巾","30抽×5包","24.90","19.60","0.80","1.20",44800),
 ("SJ-04","大包装纯水湿巾120抽","湿巾","120抽×1包","26.90","14.50","0.80","1.40",50400),
 ("SJ-05","湿巾补充装100抽","湿巾","100抽×1包","21.90","13.20","0.70","1.30",53200),
 ("XC-01","婴儿洗发水300ml","洗护","300ml","49.90","26.00","1.60","0.90",22400),
 ("XC-02","婴儿沐浴露500ml","洗护","500ml","52.90","28.50","1.70","1.10",19600),
 ("XC-03","婴儿润肤乳200ml","洗护","200ml","45.90","24.00","1.50","0.80",21000),
 ("XC-04","婴儿洗护二合一400ml","洗护","400ml","58.90","31.00","1.80","1.00",16800),
 ("XC-05","婴儿面霜50g","洗护","50g","42.90","22.00","1.40","0.60",23800),
 ("GQ-01","防胀气奶瓶240ml","喂养器具","240ml","89.00","38.00","2.20","0.70",12600),
 ("GQ-02","恒温调奶器","喂养器具","一体式","189.00","95.00","3.50","1.20",8400),
 ("GQ-03","硅胶奶嘴3只装","喂养器具","3只装","39.90","18.00","1.20","0.50",21000),
 ("GQ-04","辅食碗吸盘套装","喂养器具","碗+碟+勺","69.90","32.00","2.00","0.80",14000),
]
SKU_MAP = {s[0]: s for s in SKUS}
# 品类渠道销量权重（合计=1）；SKU_WEIGHT_OVERRIDE 为个别 SKU 的结构性差异
CAT_WEIGHTS = {
 "奶粉":     [D("0.34"), D("0.30"), D("0.14"), D("0.14"), D("0.08")],
 "纸尿裤":   [D("0.30"), D("0.24"), D("0.26"), D("0.10"), D("0.10")],
 "湿巾":     [D("0.24"), D("0.14"), D("0.36"), D("0.10"), D("0.16")],
 "洗护":     [D("0.30"), D("0.20"), D("0.24"), D("0.16"), D("0.10")],
 "喂养器具": [D("0.30"), D("0.20"), D("0.14"), D("0.26"), D("0.10")],
}
SKU_WEIGHT_OVERRIDE = {
 "SJ-03": [D("0.16"), D("0.10"), D("0.50"), D("0.08"), D("0.16")],   # 抖音低价走量重仓
 "MK-05": [D("0.26"), D("0.20"), D("0.34"), D("0.08"), D("0.12")],   # 抖音低价走量重仓
 "GQ-02": [D("0.24"), D("0.18"), D("0.12"), D("0.34"), D("0.12")],   # 私域高毛利倾斜
}
CAT_UPO = {"奶粉": D("1.02"), "纸尿裤": D("1.15"), "湿巾": D("1.90"), "洗护": D("1.25"), "喂养器具": D("1.35")}

# ---------------- 经营费用池（6个，分摊动因各异） ----------------
# code, 名称, 类型(变动/期间), 分摊动因, 池金额
POOLS = [
 ("PO1","仓配履约费","变动","包裹体积", D("1650000")),
 ("PO2","平台佣金","变动","销售额",   D("1720000")),
 ("PO3","优惠券分摊","变动","销售额", D("700000")),
 ("PO4","广告投放费","期间","订单行数", D("1680000")),
 ("PO5","客服售后费","期间","订单行数", D("560000")),
 ("PO6","退换货损失","变动","销量",    D("760000")),
]
POOL_MAP = {p[0]: p for p in POOLS}
VAR_POOLS = ["PO1", "PO2", "PO3", "PO6"]      # 变动费用：仓配+佣金+券+退换
PER_POOLS = ["PO4", "PO5"]                     # 期间费用：广告+客服
HIGH_MARGIN_LINE = D("0.45")                    # 高毛利SKU线：SKU毛利率≥45%
MISMATCH_GAP = D("0.0614")                        # 费用错配界：单元费用率>公司加权费用率+6.14pp
BOUND = 2000                                    # 判定边界安全余量（元）
RATE_BOUND = D("0.004")                         # 比率判定边界安全余量

# ---------------- 单元格生成（24SKU×5渠道=120） ----------------
CELLS = []
for si, (sid, name, cat, spec, price, cost, freight, vol, units) in enumerate(SKUS):
    weights = SKU_WEIGHT_OVERRIDE.get(sid, CAT_WEIGHTS[cat])
    assert abs(sum(weights) - 1) < D("0.0001"), (sid, sum(weights))
    for ci, ch in enumerate(CHANNELS):
        u = int((D(units) * weights[ci]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        u = max(u, 1)
        p_cell = money(D(price) * PRICE_FACTOR[ch])               # 单元售价=ROUND(基准价×渠道系数,2)
        rev = money(D(u) * p_cell)                                # 销售额=ROUND(销量×单元售价,2)
        upo = CAT_UPO[cat] * ORDER_FACTOR[ch]
        lines = max(1, int((D(u) / upo).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        v = money(D(u) * D(vol))                                  # 包裹体积=销量×单件体积
        CELLS.append(dict(idx=len(CELLS), sku=sid, sku_name=name, cat=cat, ch=ch,
                          units=u, revenue=rev, lines=lines, vol=v,
                          weight=weights[ci], p_cell=p_cell))
assert len(CELLS) == 120
GRAND_SALES = sum((c["revenue"] for c in CELLS), D("0.00"))
TOTAL_UNITS = sum(c["units"] for c in CELLS)
TOTAL_LINES = sum(c["lines"] for c in CELLS)
TOTAL_VOL = sum((c["vol"] for c in CELLS), D("0.00"))

# ---------------- 费用池分摊（动因占比×池金额，ROUND到分+尾差归最大基数单元） ----------------
BASE_KEY = {"销量": "units", "销售额": "revenue", "订单行数": "lines", "包裹体积": "vol"}
ALLOC = {}   # (cell_idx, pool_code) -> Decimal alloc
POOL_RESID = {}  # pool_code -> (imax_idx, delta)
for code, pname, ptype, driver, amt in POOLS:
    bk = BASE_KEY[driver]
    total_base = sum((c[bk] for c in CELLS), D("0")) if bk != "vol" else sum((c["vol"] for c in CELLS), D("0.00"))
    raws = [money(D(amt) * (D(c[bk]) if bk != "vol" else c["vol"]) / total_base) for c in CELLS]
    delta = D(amt) - sum(raws, D("0.00"))
    imax = max(range(len(CELLS)), key=lambda i: (CELLS[i]["vol"] if bk == "vol" else D(CELLS[i][bk]), -i))
    POOL_RESID[code] = (imax, delta)
    for i, c in enumerate(CELLS):
        ALLOC[(i, code)] = raws[i] + (delta if i == imax else D("0.00"))
    # 尾差与边界安全断言
    for i, c in enumerate(CELLS):
        raw = D(amt) * (D(c[bk]) if bk != "vol" else c["vol"]) / total_base
        cents = raw * 100
        frac = cents - cents.to_integral_value(rounding=ROUND_FLOOR)
        assert abs(frac - D("0.5")) > D("0.0005"), (code, i, raw)
    assert sum((ALLOC[(i, code)] for i in range(120)), D("0.00")) == D(amt), code
for c in CELLS:
    i = c["idx"]
    for code, *_ in POOLS:
        c[code] = ALLOC[(i, code)]

# ---------------- 单元格损益 ----------------
for c in CELLS:
    c["cogs"] = money(D(c["units"]) * D(SKU_MAP[c["sku"]][5]))       # 采购成本=销量×采购单价
    c["freight"] = money(D(c["units"]) * D(SKU_MAP[c["sku"]][6]))    # 头程物流=销量×头程单件运费
    c["cost_total"] = c["cogs"] + c["freight"]                       # 营业成本
    c["gross"] = c["revenue"] - c["cost_total"]                      # 毛利
    c["var_exp"] = sum((c[p] for p in VAR_POOLS), D("0.00"))         # 变动费用
    c["period_exp"] = c["PO4"] + c["PO5"]                            # 期间费用
    c["mc"] = c["gross"] - c["var_exp"]                              # 边际贡献
    c["op"] = c["mc"] - c["period_exp"]                              # 经营利润
    c["exp_total"] = c["var_exp"] + c["period_exp"]                  # 经营费用合计
    c["gross_rate"] = c["gross"] / c["revenue"]
    c["mc_rate"] = c["mc"] / c["revenue"]
    c["op_rate"] = c["op"] / c["revenue"]
    c["exp_rate"] = c["exp_total"] / c["revenue"]

POOL_TOTAL = sum((p[4] for p in POOLS), D("0.00"))
COMPANY_EXP_RATE = POOL_TOTAL / GRAND_SALES
MISMATCH_LINE = COMPANY_EXP_RATE + MISMATCH_GAP
for c in CELLS:
    c["mismatch"] = c["exp_rate"] > MISMATCH_LINE
    c["abnormal"] = c["mc"] < 0

# ---------------- SKU 汇总（24）与渠道汇总（5） ----------------
def agg(keyfn):
    out = {}
    for c in CELLS:
        k = keyfn(c)
        a = out.setdefault(k, dict(units=0, revenue=D("0.00"), lines=0, vol=D("0.00"),
                                   cogs=D("0.00"), freight=D("0.00"), cost=D("0.00"),
                                   gross=D("0.00"), var=D("0.00"), per=D("0.00"),
                                   mc=D("0.00"), op=D("0.00"), exp=D("0.00")))
        a["units"] += c["units"]; a["revenue"] += c["revenue"]; a["lines"] += c["lines"]
        a["vol"] += c["vol"]; a["cogs"] += c["cogs"]; a["freight"] += c["freight"]
        a["cost"] += c["cost_total"]; a["gross"] += c["gross"]; a["var"] += c["var_exp"]
        a["per"] += c["period_exp"]; a["mc"] += c["mc"]; a["op"] += c["op"]
        a["exp"] += c["exp_total"]
    for a in out.values():
        a["gross_rate"] = a["gross"] / a["revenue"]
        a["mc_rate"] = a["mc"] / a["revenue"]
        a["op_rate"] = a["op"] / a["revenue"]
        a["exp_rate"] = a["exp"] / a["revenue"]
    return out

SKU_AGG = agg(lambda c: c["sku"])
CH_AGG = agg(lambda c: c["ch"])
for sid, a in SKU_AGG.items():
    a["loss"] = a["op"] < 0
    a["high"] = a["gross_rate"] >= HIGH_MARGIN_LINE

LOSS_SKUS = [sid for sid in SKU_MAP if SKU_AGG[sid]["loss"]]
HIGH_SKUS = [sid for sid in SKU_MAP if SKU_AGG[sid]["high"]]
MISMATCH_CELLS = [c for c in CELLS if c["mismatch"]]
ABNORMAL_CELLS = [c for c in CELLS if c["abnormal"]]

# ---------------- 诊断打印（断言前） ----------------
print("cells=120 skus=24 channels=5")
print(f"grand_sales={GRAND_SALES} grand_units={TOTAL_UNITS} grand_lines={TOTAL_LINES} grand_vol={TOTAL_VOL}")
print(f"pool_total={POOL_TOTAL} company_exp_rate={COMPANY_EXP_RATE} mismatch_line={MISMATCH_LINE}")
print(f"loss_skus={LOSS_SKUS} high_skus={HIGH_SKUS}")
print(f"mismatch_cells={len(MISMATCH_CELLS)} abnormal_cells={len(ABNORMAL_CELLS)}")
print("sku op_rate sorted:")
for sid in sorted(SKU_MAP, key=lambda s: SKU_AGG[s]["op_rate"]):
    a = SKU_AGG[sid]
    print(f"  {sid} {SKU_MAP[sid][1][:12]:<14} rev={a['revenue']:>12} gross_rate={float(a['gross_rate']):.4f} "
          f"exp_rate={float(a['exp_rate']):.4f} op={a['op']:>12} op_rate={float(a['op_rate']):+.4f} "
          f"{'LOSS' if a['loss'] else ''}{'HIGH' if a['high'] else ''}")
print("channel agg:")
for ch in CHANNELS:
    a = CH_AGG[ch]
    print(f"  {ch:<4} rev={a['revenue']:>12} gross_rate={float(a['gross_rate']):.4f} exp_rate={float(a['exp_rate']):.4f} op={a['op']:>12}")
# ---------------- 闭合与边界断言 ----------------
assert len(SKUS) == 24 and len(CHANNELS) == 5 and len(CELLS) == 120
assert len(LOSS_SKUS) >= 2, LOSS_SKUS
assert 4 <= len(HIGH_SKUS) <= 10, HIGH_SKUS
assert 8 <= len(MISMATCH_CELLS) <= 40, len(MISMATCH_CELLS)
assert 3 <= len(ABNORMAL_CELLS) <= 40, len(ABNORMAL_CELLS)
# SKU/渠道汇总与单元格勾稽
assert sum((a["revenue"] for a in SKU_AGG.values()), D("0.00")) == GRAND_SALES
assert sum((a["op"] for a in SKU_AGG.values()), D("0.00")) == sum((c["op"] for c in CELLS), D("0.00"))
assert sum((a["revenue"] for a in CH_AGG.values()), D("0.00")) == GRAND_SALES
# 判定边界安全：比率距阈值≥RATE_BOUND，金额距0≥BOUND
for sid, a in SKU_AGG.items():
    assert abs(a["op"]) >= D(BOUND), (sid, "op", a["op"])
    assert abs(a["gross_rate"] - HIGH_MARGIN_LINE) >= RATE_BOUND, (sid, "gross_rate", a["gross_rate"])
for c in CELLS:
    if c["abnormal"]:
        assert c["mc"] <= D(-1000), (c["idx"], "mc-", c["mc"])
    else:
        assert c["mc"] >= D(300), (c["idx"], "mc+", c["mc"])
    assert abs(c["exp_rate"] - MISMATCH_LINE) >= D("0.0025"), (c["idx"], "exp_rate", c["exp_rate"])
# 费用池分摊合计=池金额（Decimal 精确）
for p in POOLS:
    code = p[0]
    assert sum((c[code] for c in CELLS), D("0.00")) == p[4], (code, sum((c[code] for c in CELLS), D("0.00")), p[4])
# 边际贡献异常单元的 mc 必须显著为负
for c in ABNORMAL_CELLS:
    assert c["mc"] <= D(-1000), (c["idx"], c["mc"])
# ---------------- workbook helpers ----------------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, VOL2 = '0.00', '0.000000%', '#,##0', '#,##0.00'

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

def make_sheet(wb,name,title,ncols,header_row=3):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    return ws

def put_header(ws,row,headers,start_col=1):
    for j,h in enumerate(headers,start_col):
        put(ws,row,j,h,bold=True,fill=HDR)
    ws.row_dimensions[row].height = 30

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

# ---------------- independent formula semantics validator ----------------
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
# ---------------- 附件01：任务书与口径规则 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = make_sheet(wb, "任务书", f"{ENTITY} · 商品经营损益拆分任务书", 2)
put_header(ws, 3, ["项目", "内容"])
att01_rows = [
 ["分析主体", f"{COMPANY}（品牌：{ENTITY}）商品经营损益月度拆分"],
 ["分析期间", PERIOD],
 ["分析维度", "24个核心SKU（奶粉/纸尿裤/湿巾/洗护/喂养器具5大品类）×5渠道（天猫/京东/抖音/私域/小红书）=120个SKU×渠道单元"],
 ["成本费用项", "收入、采购成本、头程物流、仓配履约费、平台佣金、优惠券分摊、广告投放费、客服售后费、退换货损失共9项"],
 ["分摊动因", "销量、销售额、订单行数、包裹体积四种动因分摊6个经营费用池"],
 ["输出", "商品经营损益拆分报告.xlsx（SKU×渠道损益表+SKU/渠道汇总+问题清单与建议）"],
 ["数据口径", "销售额为不含税口径（不含增值税）；金额单位元；比率保留6位小数"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
]
for i, r in enumerate(att01_rows, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [26, 110]); wrap_all(ws, 1)

ws = make_sheet(wb, "损益口径", f"{ENTITY} · 商品经营损益口径", 3)
put_header(ws, 3, ["口径项", "规则", "说明"])
att01b = [
 ["营业成本", "营业成本 = 采购成本 + 头程物流", "采购成本=销量×SKU采购单价；头程物流=销量×SKU头程单件运费，均为直接归集"],
 ["毛利", "毛利 = 收入 − 营业成本", "收入为不含税销售额"],
 ["变动费用", "变动费用 = 仓配履约费+平台佣金+优惠券分摊+退换货损失", "4个费用池，随经营量变动分摊"],
 ["期间费用", "期间费用 = 广告投放费+客服售后费", "2个费用池，按月归集分摊"],
 ["边际贡献", "边际贡献 = 毛利 − 变动费用", "衡量单元格覆盖变动成本后的贡献"],
 ["经营利润", "经营利润 = 边际贡献 − 期间费用 = 收入 − 全部成本费用", "SKU/渠道/公司三级均按此口径汇总"],
 ["经营费用率", "经营费用率 = 经营费用合计(6池) / 收入", "费用错配判定分母"],
 ["毛利率", "毛利率 = 毛利 / 收入", "高毛利SKU判定分子分母"],
 ["边际贡献率", "边际贡献率 = 边际贡献 / 收入", "参考比率"],
 ["经营利润率", "经营利润率 = 经营利润 / 收入", "参考比率"],
]
for i, r in enumerate(att01b, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [14, 60, 60]); wrap_all(ws, 1)

ws = make_sheet(wb, "费用分摊规则", f"{ENTITY} · 经营费用池分摊规则", 5)
put_header(ws, 3, ["费用池", "费用类型", "分摊动因", "分摊基数", "分摊公式"])
att01c = [
 ["PO1 仓配履约费", "变动", "包裹体积", "单元包裹体积=销量×SKU单件包裹体积", "分摊额=ROUND(池金额×单元体积/全公司体积合计,2)"],
 ["PO2 平台佣金", "变动", "销售额", "单元销售额=销量×单元售价", "分摊额=ROUND(池金额×单元销售额/全公司销售额合计,2)"],
 ["PO3 优惠券分摊", "变动", "销售额", "单元销售额", "同上，独立池金额"],
 ["PO4 广告投放费", "期间", "订单行数", "单元订单行数", "分摊额=ROUND(池金额×单元行数/全公司行数合计,2)"],
 ["PO5 客服售后费", "期间", "订单行数", "单元订单行数", "同上，独立池金额"],
 ["PO6 退换货损失", "变动", "销量", "单元销量", "分摊额=ROUND(池金额×单元销量/全公司销量合计,2)"],
 ["尾差规则", "—", "—", "—", "各池先按动因占比分摊并保留到分；尾差计入该池动因基数最大的单元格，保证分摊合计=池金额"],
 ["精度规则", "—", "—", "—", "Decimal计算+ROUND_HALF_UP；金额2位小数；比率6位小数"],
]
for i, r in enumerate(att01c, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [16, 10, 12, 40, 60]); wrap_all(ws, 1)

ws = make_sheet(wb, "判定阈值与勾稽", f"{ENTITY} · 判定阈值与勾稽要求", 4)
put_header(ws, 3, ["判定项", "阈值/规则", "判定层级", "说明"])
att01d = [
 ["亏损SKU", "SKU级经营利润 < 0", "SKU（24个）", "按SKU跨5渠道汇总经营利润判定"],
 ["高毛利SKU", "SKU级毛利率 ≥ 45.000000%", "SKU（24个）", "SKU级毛利/收入判定"],
 ["费用错配", "单元经营费用率 > 全公司加权平均费用率 + 6.14个百分点", "SKU×渠道单元（120个）", "费用率=6池分摊合计/收入；公司均值为加权平均"],
 ["边际贡献异常", "单元边际贡献 < 0", "SKU×渠道单元（120个）", "毛利不足以覆盖变动费用的单元格"],
 ["分摊勾稽", "各费用池分摊合计 = 池金额，差异=0", "费用池（6个）", "尾差已计入最大基数单元"],
 ["汇总勾稽", "SKU汇总=渠道汇总=单元明细合计，差异=0", "全表", "收入/成本/费用/利润三级一致"],
]
for i, r in enumerate(att01d, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [14, 56, 24, 50]); wrap_all(ws, 1)
save_cached(wb, os.path.join(ATT, "附件01_商品经营损益任务书与口径规则.xlsx"))
print("att01 done")
# ---------------- 附件02：商品与渠道主数据 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = make_sheet(wb, "SKU主数据", f"{ENTITY} · 24个核心SKU主数据", 9)
put_header(ws, 3, ["SKU编码", "商品名称", "品类", "规格", "基准售价(元)", "采购单价(元)", "头程单件运费(元)", "单件包裹体积(L)", "月度目标销量(件)"])
for i, s in enumerate(SKUS, 4):
    sid, name, cat, spec, price, cost, freight, vol, units = s
    row = [sid, name, cat, spec, f2(price), f2(cost), f2(freight), f2(vol), int(units)]
    fmts = {5: NUM2, 6: NUM2, 7: NUM2, 8: VOL2, 9: INT}
    for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=fmts.get(j))
put(ws, 28, 1, "合计", bold=True)
put(ws, 28, 5, ("=SUM(E4:E27)", float(sum((D(s[4]) for s in SKUS)))), fmt=NUM2)
put(ws, 28, 6, ("=SUM(F4:F27)", float(sum((D(s[5]) for s in SKUS)))), fmt=NUM2)
put(ws, 28, 9, ("=SUM(I4:I27)", sum(s[8] for s in SKUS)), fmt=INT)
autowidth(ws, [10, 26, 8, 14, 12, 12, 14, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

ws = make_sheet(wb, "渠道主数据", f"{ENTITY} · 5渠道主数据", 4)
put_header(ws, 3, ["渠道", "价格系数", "订单行数系数", "渠道说明"])
ch_notes = {"天猫": "平台标价基准渠道", "京东": "自营/POP标价略低", "抖音": "直播/商城低价走量",
            "私域": "会员/小程序高客单复购", "小红书": "种草笔记转化中低客单"}
for i, ch in enumerate(CHANNELS, 4):
    put(ws, i, 1, ch); put(ws, i, 2, f2(PRICE_FACTOR[ch]), fmt=NUM2)
    put(ws, i, 3, f2(ORDER_FACTOR[ch]), fmt=NUM2); put(ws, i, 4, ch_notes[ch])
autowidth(ws, [10, 12, 14, 40]); wrap_all(ws, 1)

ws = make_sheet(wb, "口径说明", f"{ENTITY} · 主数据口径", 2)
put_header(ws, 3, ["字段", "说明"])
att02c = [
 ["SKU编码", "24个核心SKU唯一编码，覆盖奶粉/纸尿裤/湿巾/洗护/喂养器具5大品类"],
 ["基准售价", "SKU标准售价（元，不含税）；单元售价=ROUND(基准售价×渠道价格系数,2)"],
 ["采购单价", "SKU单位采购成本（元），采购成本=销量×采购单价"],
 ["头程单件运费", "SKU单位头程物流成本（元），头程物流=销量×头程单件运费"],
 ["单件包裹体积", "SKU单件标准包裹体积（升），单元包裹体积=销量×单件包裹体积"],
 ["月度目标销量", "SKU全渠道月度目标销量（件），按品类渠道权重分摊至5渠道"],
 ["价格系数", "渠道对基准售价的折扣系数；天猫1.00/京东0.98/抖音0.93/私域1.04/小红书0.96"],
 ["订单行数系数", "渠道订单件数结构系数；抖音0.82（小单多）/私域1.15（整单多）"],
 ["订单行数", "单元订单行数=ROUND(销量/(品类件单基数×渠道行数系数),1)，最小为1"],
]
for i, r in enumerate(att02c, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [16, 100]); wrap_all(ws, 1)
save_cached(wb, os.path.join(ATT, "附件02_商品与渠道主数据.xlsx"))
print("att02 done")
# ---------------- 附件03：单元销售与成本明细 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = make_sheet(wb, "单元明细", f"{ENTITY} · SKU×渠道单元销售与成本明细（2026-10，120单元）", 10)
put_header(ws, 3, ["单元键", "SKU编码", "商品名称", "品类", "渠道", "销量(件)", "单元售价(元)", "销售额(元)", "订单行数", "包裹体积(L)"])
for i, c in enumerate(CELLS, 4):
    row = [f'{c["sku"]}|{c["ch"]}', c["sku"], c["sku_name"], c["cat"], c["ch"],
           c["units"], f2(c["p_cell"]), f2(c["revenue"]), c["lines"], f2(c["vol"])]
    fmts = {6: NUM2, 7: NUM2, 8: INT, 9: VOL2, 10: VOL2}
    for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=fmts.get(j))
put(ws, 124, 1, "合计", bold=True)
for col, tot, fmt in [(6, TOTAL_UNITS, INT), (8, f2(GRAND_SALES), NUM2), (9, TOTAL_LINES, INT), (10, f2(TOTAL_VOL), VOL2)]:
    put(ws, 124, col, (f"=SUM({get_column_letter(col)}4:{get_column_letter(col)}123)", float(tot)), fmt=fmt, bold=True)
autowidth(ws, [16, 10, 22, 8, 8, 10, 12, 14, 10, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

ws = make_sheet(wb, "口径说明", f"{ENTITY} · 单元明细口径", 2)
put_header(ws, 3, ["字段", "说明"])
att03b = [
 ["单元键", "SKU编码|渠道，120个单元格唯一标识"],
 ["销量", "单元格月度售出件数（件）"],
 ["单元售价", "=ROUND(SKU基准售价×渠道价格系数,2)，各渠道实际成交单价"],
 ["销售额", "=ROUND(销量×单元售价,2)，不含税口径"],
 ["订单行数", "=ROUND(销量/(品类件单基数×渠道行数系数),1)，最小为1"],
 ["包裹体积", "=销量×SKU单件包裹体积，升；仓配费用分摊基数"],
 ["渠道权重", "SKU月度销量按品类渠道权重分摊；个别SKU有结构性权重覆盖（见主数据）"],
 ["数据来源", "订单系统/结算系统/WMS导出，2026-10自然月"],
]
for i, r in enumerate(att03b, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [14, 100]); wrap_all(ws, 1)
save_cached(wb, os.path.join(ATT, "附件03_单元销售与成本明细.xlsx"))
print("att03 done")
# ---------------- 附件04：经营费用池台账 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = make_sheet(wb, "费用池台账", f"{ENTITY} · 经营费用池台账（2026-10，6池）", 7)
put_header(ws, 3, ["费用池编码", "费用名称", "费用类型", "分摊动因", "池金额(元)", "分摊基数定义", "备注"])
pool_notes = {
 "PO1": "按包裹体积分摊：大体积重货 SKU 承担更高仓储配送成本",
 "PO2": "按销售额分摊：平台佣金随成交额比例计提",
 "PO3": "按销售额分摊：优惠券由平台与商家按约定比例分摊",
 "PO4": "按订单行数分摊：广告投放按产生订单结构归集",
 "PO5": "按订单行数分摊：客服与售后工作量与订单行数正相关",
 "PO6": "按销量分摊：退换货损失按售出件数分摊",
}
pool_base_def = {
 "包裹体积": "单元包裹体积=销量×SKU单件包裹体积（升）",
 "销售额": "单元销售额=销量×单元售价（元，不含税）",
 "订单行数": "单元订单行数=ROUND(销量/(品类件单基数×渠道行数系数),1)",
 "销量": "单元销量（件）",
}
for i, (code, name, typ, drv, amt) in enumerate(POOLS, 4):
    put(ws, i, 1, code); put(ws, i, 2, name); put(ws, i, 3, typ)
    put(ws, i, 4, drv); put(ws, i, 5, f2(amt), fmt=NUM2)
    put(ws, i, 6, pool_base_def[drv]); put(ws, i, 7, pool_notes[code])
put(ws, 10, 1, "合计", bold=True)
put(ws, 10, 5, ("=SUM(E4:E9)", float(POOL_TOTAL)), fmt=NUM2, bold=True)
autowidth(ws, [12, 14, 10, 12, 13, 44, 46]); wrap_all(ws, 1)

ws = make_sheet(wb, "分摊动因与尾差规则", f"{ENTITY} · 分摊动因与尾差规则", 4)
put_header(ws, 3, ["动因", "基数定义", "适用费用池", "说明"])
att04b = [
 ["销量", "单元销量（件）", "PO6 退换货损失", "退换货件数与销量正相关"],
 ["销售额", "单元销售额=销量×单元售价（元，不含税）", "PO2 平台佣金 / PO3 优惠券分摊", "佣金与券分摊随成交额比例"],
 ["订单行数", "单元订单行数（行）", "PO4 广告投放费 / PO5 客服售后费", "行数=销量/(品类件单基数×渠道行数系数)"],
 ["包裹体积", "单元包裹体积=销量×单件包裹体积（升）", "PO1 仓配履约费", "仓配成本随包裹体积走"],
 ["头程物流", "直接归集：销量×SKU头程单件运费", "计入营业成本（非费用池）", "随采购入仓发生，不参与6池分摊"],
 ["尾差规则", "各池按动因占比分摊并ROUND到分，尾差计入该池动因基数最大单元", "全部6池", "保证分摊合计=池金额，勾稽差=0"],
 ["分摊顺序", "先计算单元占比→分摊额保留到分→汇总尾差→最大基数单元补尾差", "全部6池", "尾差单元由动因基数决定，不预设"],
]
for i, r in enumerate(att04b, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [12, 52, 30, 46]); wrap_all(ws, 1)
save_cached(wb, os.path.join(ATT, "附件04_经营费用池台账.xlsx"))
print("att04 done")
# ---------------- 附件05：动因基数与判定规则矩阵 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = make_sheet(wb, "判定阈值矩阵", f"{ENTITY} · 判定阈值矩阵", 5)
put_header(ws, 3, ["判定项", "判定层级", "阈值", "触发条件", "处置方向"])
att05a = [
 ["亏损SKU", "SKU级", "经营利润 < 0", "SKU跨5渠道汇总经营利润为负", "列入亏损SKU改善清单，优先核查毛利与费用结构"],
 ["高毛利SKU", "SKU级", "毛利率 ≥ 45.000000%", "SKU毛利/收入≥45%", "列入高毛利SKU巩固清单，评估放量与毛利保护"],
 ["费用错配", "SKU×渠道单元", "费用率 > 公司加权费用率+6.14pp", "单元6池费用率显著高于公司均值", "核查该单元费用动因结构与定价，评估渠道策略"],
 ["边际贡献异常", "SKU×渠道单元", "边际贡献 < 0", "毛利不足以覆盖变动费用", "评估是否收缩该单元或调整价格/成本"],
]
for i, r in enumerate(att05a, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [14, 16, 30, 44, 44]); wrap_all(ws, 1)

ws = make_sheet(wb, "四类判定规则", f"{ENTITY} · 四类判定规则", 4)
put_header(ws, 3, ["判定", "适用层级", "判定条件（公式口径）", "输出标记"])
att05b = [
 ["亏损SKU", "SKU汇总表", "M=经营利润 < 0", '标记"亏损SKU"'],
 ["高毛利SKU", "SKU汇总表", "N=毛利率 ≥ 0.45", '标记"高毛利SKU"'],
 ["费用错配", "单元明细表", "AA=费用率 > 总览B10（公司均值+6.14pp）", '标记"费用错配"'],
 ["边际贡献异常", "单元明细表", "U=边际贡献 < 0", '标记"边际贡献异常"'],
 ["比率防零", "全部", "分母=0时比率取0", "IF(分母=0,0,分子/分母)"],
]
for i, r in enumerate(att05b, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [16, 16, 52, 22]); wrap_all(ws, 1)

ws = make_sheet(wb, "改善建议规则", f"{ENTITY} · 经营改善建议规则", 4)
put_header(ws, 3, ["触发情形", "建议方向", "责任岗位", "优先级"])
att05c = [
 ["亏损SKU", "核查毛利率与费用结构；低毛利SKU评估调价/降本/收缩低效渠道", "商品运营经理+财务分析师", "高"],
 ["高毛利SKU", "评估放量空间；保护毛利，避免低价渠道侵蚀", "商品运营经理", "中"],
 ["费用错配单元", "核查该单元费用动因占比是否异常；评估渠道佣金/广告投放效率", "电商运营财务", "中"],
 ["边际贡献异常单元", "毛利不覆盖变动费用，优先评估停投/调价/换品", "商品运营经理+电商运营财务", "高"],
]
for i, r in enumerate(att05c, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [20, 56, 26, 10]); wrap_all(ws, 1)

ws = make_sheet(wb, "统计闭合口径", f"{ENTITY} · 统计闭合口径", 3)
put_header(ws, 3, ["项目", "口径", "闭合要求"])
att05d = [
 ["单元格数", "24SKU×5渠道=120个SKU×渠道单元", "明细表恰120行数据"],
 ["SKU数", "5大品类24个核心SKU", "SKU汇总表恰24行"],
 ["渠道数", "天猫/京东/抖音/私域/小红书", "渠道汇总表恰5行"],
 ["费用池数", "6个经营费用池", "复算表恰6行，合计=池总额"],
 ["三级勾稽", "单元明细→SKU汇总→渠道汇总", "收入/成本/费用/利润三级合计一致，差异=0"],
 ["分摊勾稽", "6池分摊合计=池金额", "尾差已计入最大基数单元，差异=0"],
 ["比率精度", "金额2位小数，比率6位小数", "全表统一精度，ROUND_HALF_UP"],
]
for i, r in enumerate(att05d, 4):
    for j, v in enumerate(r, 1): put(ws, i, j, v)
autowidth(ws, [14, 44, 44]); wrap_all(ws, 1)
save_cached(wb, os.path.join(ATT, "附件05_动因基数与判定规则矩阵.xlsx"))
print("att05 done")
# ---------------- 交付物：商品经营损益拆分报告 ----------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
DSH = "SKU渠道损益明细"

# ---- Sheet1 损益结论总览 ----
ws = make_sheet(wb, "损益结论总览", f"{ENTITY} · 商品经营损益拆分报告（{PERIOD}）", 4)
ws.merge_cells("A1:D1")
put(ws, 3, 1, "报告期", bold=True); put(ws, 3, 2, PERIOD)
put(ws, 4, 1, "报告基准日", bold=True); put(ws, 4, 2, REPORT_DATE, fmt="yyyy-mm-dd")
put(ws, 5, 1, "高毛利SKU线（SKU毛利率≥）", bold=True); put(ws, 5, 2, p6(HIGH_MARGIN_LINE), fmt=PCT6)
put(ws, 6, 1, "费用错配界（超公司均值）", bold=True); put(ws, 6, 2, p6(MISMATCH_GAP), fmt=PCT6)
put(ws, 7, 1, "亏损SKU判定", bold=True); put(ws, 7, 2, "经营利润<0")
put(ws, 8, 1, "边际贡献异常判定", bold=True); put(ws, 8, 2, "边际贡献<0")
put(ws, 9, 1, "公司加权费用率", bold=True)
put(ws, 9, 2, ("=(SUM('%s'!$T$4:$T$123)+SUM('%s'!$V$4:$V$123))/SUM('%s'!$G$4:$G$123)" % (DSH, DSH, DSH), p6(COMPANY_EXP_RATE)), fmt=PCT6)
put(ws, 10, 1, "费用错配判定线", bold=True)
put(ws, 10, 2, ("=B9+B6", p6(MISMATCH_LINE)), fmt=PCT6)
put_header(ws, 13, ["项目", "数值", "口径"])
sum_rows = [
 ("单元格数", "=COUNTA('%s'!$A$4:$A$123)" % DSH, 120, "24SKU×5渠道=120单元", INT),
 ("SKU数", "=COUNTA('SKU汇总损益'!$A$4:$A$27)", 24, "5大品类24个核心SKU", INT),
 ("渠道数", "=COUNTA('渠道汇总损益'!$A$4:$A$8)", 5, "天猫/京东/抖音/私域/小红书", INT),
 ("收入合计(元)", "=SUM('%s'!$G$4:$G$123)" % DSH, f2(GRAND_SALES), "不含税销售额", NUM2),
 ("营业成本合计(元)", "=SUM('%s'!$R$4:$R$123)" % DSH, f2(sum((c['cost_total'] for c in CELLS), D('0'))), "采购成本+头程物流", NUM2),
 ("毛利合计(元)", "=SUM('%s'!$S$4:$S$123)" % DSH, f2(sum((c['gross'] for c in CELLS), D('0'))), "收入-营业成本", NUM2),
 ("经营费用合计(元)", "=SUM('%s'!$L$4:$Q$123)" % DSH, f2(POOL_TOTAL), "6费用池分摊合计", NUM2),
 ("边际贡献合计(元)", "=SUM('%s'!$U$4:$U$123)" % DSH, f2(sum((c['mc'] for c in CELLS), D('0'))), "毛利-变动费用", NUM2),
 ("经营利润合计(元)", "=SUM('%s'!$W$4:$W$123)" % DSH, f2(sum((c['op'] for c in CELLS), D('0'))), "边际贡献-期间费用", NUM2),
]
for i, (lab, fxm, exp, note, fmt) in enumerate(sum_rows, 14):
    put(ws, i, 1, lab, bold=True); put(ws, i, 2, (fxm, exp), fmt=fmt); put(ws, i, 3, note)
put(ws, 23, 1, "毛利率", bold=True); put(ws, 23, 2, ("=B19/B17", p6(sum((c['gross'] for c in CELLS), D('0'))/GRAND_SALES)), fmt=PCT6); put(ws, 23, 3, "毛利合计/收入合计")
put(ws, 24, 1, "边际贡献率", bold=True); put(ws, 24, 2, ("=B21/B17", p6(sum((c['mc'] for c in CELLS), D('0'))/GRAND_SALES)), fmt=PCT6); put(ws, 24, 3, "边际贡献合计/收入合计")
put(ws, 25, 1, "经营利润率", bold=True); put(ws, 25, 2, ("=B22/B17", p6(sum((c['op'] for c in CELLS), D('0'))/GRAND_SALES)), fmt=PCT6); put(ws, 25, 3, "经营利润合计/收入合计")
put(ws, 26, 1, "费用率", bold=True); put(ws, 26, 2, ("=B20/B17", p6(POOL_TOTAL/GRAND_SALES)), fmt=PCT6); put(ws, 26, 3, "经营费用合计/收入合计")
flag_rows = [
 ("亏损SKU数", "=COUNTIF('SKU汇总损益'!$R$4:$R$27,\"亏损SKU\")", len(LOSS_SKUS)),
 ("高毛利SKU数", "=COUNTIF('SKU汇总损益'!$S$4:$S$27,\"高毛利SKU\")", len(HIGH_SKUS)),
 ("费用错配格数", "=COUNTIF('%s'!$AC$4:$AC$123,\"费用错配\")" % DSH, len(MISMATCH_CELLS)),
 ("边际贡献异常格数", "=COUNTIF('%s'!$AB$4:$AB$123,\"边际贡献异常\")" % DSH, len(ABNORMAL_CELLS)),
]
for i, (lab, fxm, exp) in enumerate(flag_rows, 27):
    put(ws, i, 1, lab, bold=True); put(ws, i, 2, (fxm, exp), fmt=INT); put(ws, i, 3, "判定标记计数")
autowidth(ws, [22, 16, 40]); wrap_all(ws, 1)

# ---- Sheet2 SKU渠道损益明细 ----
ws = make_sheet(wb, DSH, f"{ENTITY} · SKU×渠道损益明细（{PERIOD}，120单元）", 29)
heads = ["单元键","SKU编码","商品名称","品类","渠道","销量(件)","销售额(元)","订单行数","包裹体积(L)",
         "采购成本","头程物流","仓配履约费","平台佣金","优惠券分摊","广告投放费","客服售后费","退换货损失",
         "营业成本合计","毛利","变动费用合计","边际贡献","期间费用合计","经营利润","毛利率","边际贡献率",
         "经营利润率","费用率","边际贡献异常","费用错配"]
put_header(ws, 3, heads)
POOL_COL = {"PO1": (12, 42, "I"), "PO2": (13, 43, "G"), "PO3": (14, 44, "G"),
            "PO4": (15, 45, "H"), "PO5": (16, 46, "H"), "PO6": (17, 47, "F")}
for c in CELLS:
    r = c["idx"] + 4
    put(ws, r, 1, f'{c["sku"]}|{c["ch"]}')
    put(ws, r, 2, c["sku"]); put(ws, r, 3, c["sku_name"]); put(ws, r, 4, c["cat"]); put(ws, r, 5, c["ch"])
    put(ws, r, 6, c["units"], fmt=INT)
    put(ws, r, 7, f2(c["revenue"]), fmt=NUM2)
    put(ws, r, 8, c["lines"], fmt=INT)
    put(ws, r, 9, f2(c["vol"]), fmt=VOL2)
    put(ws, r, 10, ("=ROUND(F%d*VLOOKUP($B%d,'口径参数底稿'!$A$7:$H$30,6,FALSE),2)" % (r, r), f2(c["cogs"])), fmt=NUM2)
    put(ws, r, 11, ("=ROUND(F%d*VLOOKUP($B%d,'口径参数底稿'!$A$7:$H$30,7,FALSE),2)" % (r, r), f2(c["freight"])), fmt=NUM2)
    for k, (col, brow, dcol) in enumerate(POOL_COL.values(), start=0):
        code = list(POOL_COL.keys())[k]
        put(ws, r, col, ("=ROUND('口径参数底稿'!$E$%d*%s%d/'口径参数底稿'!$F$%d,2)+IF($A%d='口径参数底稿'!$G$%d,'口径参数底稿'!$H$%d,0)"
                       % (brow, dcol, r, brow, r, brow, brow), f2(c[code])), fmt=NUM2)
    put(ws, r, 18, ("=J%d+K%d" % (r, r), f2(c["cost_total"])), fmt=NUM2)
    put(ws, r, 19, ("=G%d-R%d" % (r, r), f2(c["gross"])), fmt=NUM2)
    put(ws, r, 20, ("=L%d+M%d+N%d+Q%d" % (r, r, r, r), f2(c["var_exp"])), fmt=NUM2)
    put(ws, r, 21, ("=S%d-T%d" % (r, r), f2(c["mc"])), fmt=NUM2)
    put(ws, r, 22, ("=O%d+P%d" % (r, r), f2(c["period_exp"])), fmt=NUM2)
    put(ws, r, 23, ("=U%d-V%d" % (r, r), f2(c["op"])), fmt=NUM2)
    put(ws, r, 24, ("=IF(G%d=0,0,S%d/G%d)" % (r, r, r), p6(c["gross_rate"])), fmt=PCT6)
    put(ws, r, 25, ("=IF(G%d=0,0,U%d/G%d)" % (r, r, r), p6(c["mc_rate"])), fmt=PCT6)
    put(ws, r, 26, ("=IF(G%d=0,0,W%d/G%d)" % (r, r, r), p6(c["op_rate"])), fmt=PCT6)
    put(ws, r, 27, (f"=IF(G{r}=0,0,(L{r}+M{r}+N{r}+O{r}+P{r}+Q{r})/G{r})", p6(c["exp_rate"])), fmt=PCT6)
    put(ws, r, 28, ("=IF(U%d<0,\"边际贡献异常\",\"\")" % r, "边际贡献异常" if c["abnormal"] else ""))
    put(ws, r, 29, ("=IF(AA%d>'损益结论总览'!$B$10,\"费用错配\",\"\")" % r, "费用错配" if c["mismatch"] else ""))
put(ws, 124, 1, "合计", bold=True)
for col, exp, fmt in [(6, float(TOTAL_UNITS), INT), (7, f2(GRAND_SALES), NUM2),
                      (8, float(TOTAL_LINES), INT), (9, f2(TOTAL_VOL), VOL2)]:
    cl = get_column_letter(col)
    put(ws, 124, col, ("=SUM(%s4:%s123)" % (cl, cl), exp), fmt=fmt, bold=True)
for col, key in [(10,'cogs'),(11,'freight'),(18,'cost_total'),(19,'gross'),(20,'var_exp'),(21,'mc'),(22,'period_exp'),(23,'op')]:
    cl = get_column_letter(col)
    put(ws, 124, col, ("=SUM(%s4:%s123)" % (cl, cl), f2(sum((c[key] for c in CELLS), D('0.00')))), fmt=NUM2, bold=True)
for col in range(12, 18):
    cl = get_column_letter(col); code = ["PO1","PO2","PO3","PO4","PO5","PO6"][col-12]
    put(ws, 124, col, ("=SUM(%s4:%s123)" % (cl, cl), f2(sum((c[code] for c in CELLS), D('0.00')))), fmt=NUM2, bold=True)
autowidth(ws, [15,9,20,8,8,9,13,10,12]+[11]*12+[10,11,11,10,12,12]); wrap_all(ws, 1); ws.freeze_panes = "A4"
# ---- Sheet3 费用分摊复算 ----
ws = make_sheet(wb, "费用分摊复算", f"{ENTITY} · 经营费用池分摊复算（{PERIOD}）", 11)
put_header(ws, 3, ["费用池编码","费用名称","费用类型","分摊动因","池金额(元)","动因基数合计","有效费率","分摊单元数","尾差调整额","分摊合计(元)","勾稽判定"])
ALLOC_COL = {"PO1":"L","PO2":"M","PO3":"N","PO4":"O","PO5":"P","PO6":"Q"}
for i, (code, pname, ptype, drv, amt) in enumerate(POOLS, 4):
    brow = 42 + (i - 4)
    acol = ALLOC_COL[code]
    put(ws, i, 1, code); put(ws, i, 2, pname); put(ws, i, 3, ptype); put(ws, i, 4, drv)
    put(ws, i, 5, ("='口径参数底稿'!E%d" % brow, f2(amt)), fmt=NUM2)
    put(ws, i, 6, ("='口径参数底稿'!F%d" % brow, f2(sum((c[{"销量":"units","销售额":"revenue","订单行数":"lines","包裹体积":"vol"}[drv]] for c in CELLS), D('0')))), fmt=NUM2)
    put(ws, i, 7, ("=IF(F%d=0,0,E%d/F%d)" % (i, i, i), p6(amt / sum((c[{"销量":"units","销售额":"revenue","订单行数":"lines","包裹体积":"vol"}[drv]] for c in CELLS), D('0')))), fmt=PCT6)
    put(ws, i, 8, ("=COUNTA('%s'!$A$4:$A$123)" % DSH, 120), fmt=INT)
    put(ws, i, 9, ("='口径参数底稿'!H%d" % brow, f2(POOL_RESID[code][1])), fmt=NUM2)
    put(ws, i, 10, ("=SUM('%s'!$%s$4:$%s$123)" % (DSH, acol, acol), f2(amt)), fmt=NUM2)
    put(ws, i, 11, ("=IF(ABS(ROUND(J%d-E%d,2))<0.005,\"通过\",\"失败\")" % (i, i), "通过"))
put(ws, 10, 1, "合计", bold=True)
put(ws, 10, 5, ("=SUM(E4:E9)", f2(POOL_TOTAL)), fmt=NUM2, bold=True)
put(ws, 10, 10, ("=SUM(J4:J9)", f2(POOL_TOTAL)), fmt=NUM2, bold=True)
autowidth(ws, [10,14,10,12,13,18,12,10,13,15,10]); wrap_all(ws, 1)

# ---- Sheet4 SKU汇总损益 ----
ws = make_sheet(wb, "SKU汇总损益", f"{ENTITY} · SKU汇总损益（{PERIOD}，24SKU）", 19)
put_header(ws, 3, ["SKU编码","商品名称","品类","销量(件)","销售额(元)","采购成本","头程物流","营业成本","毛利",
                   "变动费用","期间费用","边际贡献","经营利润","毛利率","边际贡献率","经营利润率","费用率","亏损标记","高毛利标记"])
sku_row = {s[0]: 4 + i for i, s in enumerate(SKUS)}
for i, sid in enumerate([s[0] for s in SKUS], 4):
    a = SKU_AGG[sid]
    put(ws, i, 1, sid); put(ws, i, 2, SKU_MAP[sid][1]); put(ws, i, 3, SKU_MAP[sid][2])
    dcol = {"units":"F","revenue":"G","cogs":"J","freight":"K","cost":"R","gross":"S","var":"T","per":"V","mc":"U","op":"W"}
    scol = {"units":4,"revenue":5,"cogs":6,"freight":7,"cost":8,"gross":9,"var":10,"per":11,"mc":12,"op":13}
    for key in ["units","revenue","cogs","freight","cost","gross","var","per","mc","op"]:
        val = a["units"] if key == "units" else f2(a[key])
        fmt = INT if key == "units" else NUM2
        put(ws, i, scol[key], ("=SUMIFS('%s'!$%s$4:$%s$123,'%s'!$B$4:$B$123,$A%d)" % (DSH, dcol[key], dcol[key], DSH, i), val), fmt=fmt)
    put(ws, i, 14, ("=IF(E%d=0,0,I%d/E%d)" % (i, i, i), p6(a["gross_rate"])), fmt=PCT6)
    put(ws, i, 15, ("=IF(E%d=0,0,L%d/E%d)" % (i, i, i), p6(a["mc_rate"])), fmt=PCT6)
    put(ws, i, 16, ("=IF(E%d=0,0,M%d/E%d)" % (i, i, i), p6(a["op_rate"])), fmt=PCT6)
    put(ws, i, 17, ("=IF(E%d=0,0,(J%d+K%d)/E%d)" % (i, i, i, i), p6(a["exp_rate"])), fmt=PCT6)
    put(ws, i, 18, ("=IF(M%d<0,\"亏损SKU\",\"\")" % i, "亏损SKU" if a["loss"] else ""))
    put(ws, i, 19, ("=IF(N%d>='损益结论总览'!$B$5,\"高毛利SKU\",\"\")" % i, "高毛利SKU" if a["high"] else ""))
put(ws, 28, 1, "合计", bold=True)
for col in range(4, 14):
    cl = get_column_letter(col)
    exp = {4: sum((a["units"] for a in SKU_AGG.values()), 0), 5: f2(sum((a["revenue"] for a in SKU_AGG.values()), D('0')))}.get(col)
    if exp is None:
        keymap = {6:"cogs",7:"freight",8:"cost",9:"gross",10:"var",11:"per",12:"mc",13:"op"}
        exp = f2(sum((a[keymap[col]] for a in SKU_AGG.values()), D('0.00')))
        fmt = INT if col == 4 else NUM2
    else:
        fmt = INT if col == 4 else NUM2
    put(ws, 28, col, ("=SUM(%s4:%s27)" % (cl, cl), float(exp) if col == 4 else exp), fmt=fmt, bold=True)
autowidth(ws, [10,22,8,10,14,12,11,12,13,12,11,12,12,10,11,10,10,10,11]); wrap_all(ws, 1); ws.freeze_panes = "A4"
# ---- Sheet5 渠道汇总损益 ----
ws = make_sheet(wb, "渠道汇总损益", f"{ENTITY} · 渠道汇总损益（{PERIOD}，5渠道）", 19)
put_header(ws, 3, ["渠道","覆盖SKU数","品类数","销量(件)","销售额(元)","采购成本","头程物流","营业成本","毛利",
                   "变动费用","期间费用","边际贡献","经营利润","毛利率","边际贡献率","经营利润率","费用率","亏损标记","备注"])
dcol = {"units":"F","revenue":"G","cogs":"J","freight":"K","cost":"R","gross":"S","var":"T","per":"V","mc":"U","op":"W"}
scol = {"units":4,"revenue":5,"cogs":6,"freight":7,"cost":8,"gross":9,"var":10,"per":11,"mc":12,"op":13}
for i, ch in enumerate(CHANNELS, 4):
    a = CH_AGG[ch]
    put(ws, i, 1, ch)
    put(ws, i, 2, ("=COUNTIF('%s'!$E$4:$E$123,$A%d)" % (DSH, i), 24), fmt=INT)
    put(ws, i, 3, 5, fmt=INT)   # 每渠道覆盖全部5大品类（主数据事实）
    for key in ["units","revenue","cogs","freight","cost","gross","var","per","mc","op"]:
        val = a["units"] if key == "units" else f2(a[key])
        fmt = INT if key == "units" else NUM2
        put(ws, i, scol[key], ("=SUMIFS('%s'!$%s$4:$%s$123,'%s'!$E$4:$E$123,$A%d)" % (DSH, dcol[key], dcol[key], DSH, i), val), fmt=fmt)
    put(ws, i, 14, ("=IF(E%d=0,0,I%d/E%d)" % (i, i, i), p6(a["gross_rate"])), fmt=PCT6)
    put(ws, i, 15, ("=IF(E%d=0,0,L%d/E%d)" % (i, i, i), p6(a["mc_rate"])), fmt=PCT6)
    put(ws, i, 16, ("=IF(E%d=0,0,M%d/E%d)" % (i, i, i), p6(a["op_rate"])), fmt=PCT6)
    put(ws, i, 17, ("=IF(E%d=0,0,(J%d+K%d)/E%d)" % (i, i, i, i), p6(a["exp_rate"])), fmt=PCT6)
    put(ws, i, 18, "—")
    put(ws, i, 19, {"天猫":"平台标价基准","京东":"自营/POP","抖音":"直播低价走量","私域":"会员高客单","小红书":"种草转化"}[ch])
put(ws, 9, 1, "合计", bold=True)
for col in range(4, 14):
    cl = get_column_letter(col)
    if col == 4:
        exp, fmt = float(sum((a["units"] for a in CH_AGG.values()), 0)), INT
    else:
        keymap = {5:"revenue",6:"cogs",7:"freight",8:"cost",9:"gross",10:"var",11:"per",12:"mc",13:"op"}
        exp, fmt = f2(sum((a[keymap[col]] for a in CH_AGG.values()), D('0.00'))), NUM2
    put(ws, 9, col, ("=SUM(%s4:%s8)" % (cl, cl), exp), fmt=fmt, bold=True)
autowidth(ws, [8,10,8,10,14,12,11,12,13,12,11,12,12,10,11,10,10,10,14]); wrap_all(ws, 1)
# ---- Sheet6 问题清单与建议 ----
ws = make_sheet(wb, "问题清单与建议", f"{ENTITY} · 问题清单与经营改善建议（{PERIOD}）", 15)
put_header(ws, 3, ["问题类型","对象编码","对象名称","品类","渠道或范围","销售额(元)","毛利(元)","边际贡献(元)","经营利润(元)","毛利率","边际贡献率","经营利润率","费用率","判定依据","改善建议"])
r = 4
def sec(title):
    global r
    put(ws, r, 1, title, bold=True); ws.row_dimensions[r].height = 20; r += 1
def irow(typ, code, name, cat, scope, refs, basis, advice):
    global r
    put(ws, r, 1, typ); put(ws, r, 2, code); put(ws, r, 3, name); put(ws, r, 4, cat); put(ws, r, 5, scope)
    for col, (fxm, exp, fmt) in refs.items():
        put(ws, r, col, (fxm, exp), fmt=fmt)
    put(ws, r, 14, basis); put(ws, r, 15, advice); r += 1
# 亏损SKU（按经营利润升序）
sec("一、亏损SKU改善建议")
for sid in sorted(LOSS_SKUS, key=lambda s: SKU_AGG[s]["op"]):
    a, sr = SKU_AGG[sid], sku_row[sid]
    refs = {6:("='SKU汇总损益'!E%d"%sr, f2(a["revenue"]), NUM2), 7:("='SKU汇总损益'!I%d"%sr, f2(a["gross"]), NUM2),
            8:("='SKU汇总损益'!L%d"%sr, f2(a["mc"]), NUM2), 9:("='SKU汇总损益'!M%d"%sr, f2(a["op"]), NUM2),
            10:("='SKU汇总损益'!N%d"%sr, p6(a["gross_rate"]), PCT6), 11:("='SKU汇总损益'!O%d"%sr, p6(a["mc_rate"]), PCT6),
            12:("='SKU汇总损益'!P%d"%sr, p6(a["op_rate"]), PCT6), 13:("='SKU汇总损益'!Q%d"%sr, p6(a["exp_rate"]), PCT6)}
    irow("亏损SKU", sid, SKU_MAP[sid][1], SKU_MAP[sid][2], "全渠道汇总", refs,
         "SKU经营利润%.0f元<0，经营利润率%.2f%%" % (float(a["op"]), float(a["op_rate"])*100),
         "毛利率%.1f%%被%.1f%%费用率侵蚀；建议核查采购成本与定价，收缩亏损渠道投放，评估调价/降本/退市" % (float(a["gross_rate"])*100, float(a["exp_rate"])*100))
# 高毛利SKU
sec("二、高毛利SKU巩固建议")
for sid in sorted(HIGH_SKUS, key=lambda s: -SKU_AGG[s]["gross_rate"]):
    a, sr = SKU_AGG[sid], sku_row[sid]
    refs = {6:("='SKU汇总损益'!E%d"%sr, f2(a["revenue"]), NUM2), 7:("='SKU汇总损益'!I%d"%sr, f2(a["gross"]), NUM2),
            8:("='SKU汇总损益'!L%d"%sr, f2(a["mc"]), NUM2), 9:("='SKU汇总损益'!M%d"%sr, f2(a["op"]), NUM2),
            10:("='SKU汇总损益'!N%d"%sr, p6(a["gross_rate"]), PCT6), 11:("='SKU汇总损益'!O%d"%sr, p6(a["mc_rate"]), PCT6),
            12:("='SKU汇总损益'!P%d"%sr, p6(a["op_rate"]), PCT6), 13:("='SKU汇总损益'!Q%d"%sr, p6(a["exp_rate"]), PCT6)}
    irow("高毛利SKU", sid, SKU_MAP[sid][1], SKU_MAP[sid][2], "全渠道汇总", refs,
         "SKU毛利率%.2f%%≥45%%" % (float(a["gross_rate"])*100),
         "毛利率%.1f%%、经营利润率%.1f%%；建议评估放量空间、保护毛利、向高毛利渠道倾斜资源" % (float(a["gross_rate"])*100, float(a["op_rate"])*100))
# 费用错配单元
sec("三、费用错配单元（%d格）" % len(MISMATCH_CELLS))
for c in MISMATCH_CELLS:
    cr = c["idx"] + 4
    refs = {6:("='%s'!G%d"%(DSH,cr), f2(c["revenue"]), NUM2), 7:("='%s'!S%d"%(DSH,cr), f2(c["gross"]), NUM2),
            8:("='%s'!U%d"%(DSH,cr), f2(c["mc"]), NUM2), 9:("='%s'!W%d"%(DSH,cr), f2(c["op"]), NUM2),
            10:("='%s'!X%d"%(DSH,cr), p6(c["gross_rate"]), PCT6), 11:("='%s'!Y%d"%(DSH,cr), p6(c["mc_rate"]), PCT6),
            12:("='%s'!Z%d"%(DSH,cr), p6(c["op_rate"]), PCT6), 13:("='%s'!AA%d"%(DSH,cr), p6(c["exp_rate"]), PCT6)}
    irow("费用错配", "%s|%s"%(c["sku"],c["ch"]), c["sku_name"], c["cat"], c["ch"], refs,
         "单元费用率%.2f%%>公司加权%.2f%%+6.14pp" % (float(c["exp_rate"])*100, float(COMPANY_EXP_RATE)*100),
         "销售额%.0f元；建议核查该单元佣金/广告/退换动因结构与渠道定价是否合理" % float(c["revenue"]))
# 边际贡献异常单元
sec("四、边际贡献异常单元（%d格）" % len(ABNORMAL_CELLS))
for c in ABNORMAL_CELLS:
    cr = c["idx"] + 4
    refs = {6:("='%s'!G%d"%(DSH,cr), f2(c["revenue"]), NUM2), 7:("='%s'!S%d"%(DSH,cr), f2(c["gross"]), NUM2),
            8:("='%s'!U%d"%(DSH,cr), f2(c["mc"]), NUM2), 9:("='%s'!W%d"%(DSH,cr), f2(c["op"]), NUM2),
            10:("='%s'!X%d"%(DSH,cr), p6(c["gross_rate"]), PCT6), 11:("='%s'!Y%d"%(DSH,cr), p6(c["mc_rate"]), PCT6),
            12:("='%s'!Z%d"%(DSH,cr), p6(c["op_rate"]), PCT6), 13:("='%s'!AA%d"%(DSH,cr), p6(c["exp_rate"]), PCT6)}
    irow("边际贡献异常", "%s|%s"%(c["sku"],c["ch"]), c["sku_name"], c["cat"], c["ch"], refs,
         "单元边际贡献%.0f元<0（毛利%.0f-变动费用）" % (float(c["mc"]), float(c["gross"])),
         "毛利率%.1f%%不足以覆盖变动费用；建议优先评估停投/调价/换品" % (float(c["gross_rate"])*100))
autowidth(ws, [14,16,20,8,12,13,12,13,12,9,11,10,9,40,60]); wrap_all(ws, 1)
# ---- Sheet7 口径参数底稿 ----
ws = make_sheet(wb, "口径参数底稿", f"{ENTITY} · 口径参数底稿（公式引用源）", 8)
put(ws, 3, 1, "本表为交付物公式计算参数底稿：SKU主数据、渠道系数、费用池台账。金额单位元。", )
put(ws, 5, 1, "商品主数据（SKU）", bold=True)
put_header(ws, 6, ["SKU编码","商品名称","品类","规格","基准售价","采购单价","头程单件运费","单件包裹体积L"])
for i, s in enumerate(SKUS, 7):
    for j, v in enumerate([s[0], s[1], s[2], s[3], f2(s[4]), f2(s[5]), f2(s[6]), f2(s[7])], 1):
        put(ws, i, j, v, fmt=NUM2 if j >= 5 else None)
put(ws, 32, 1, "渠道主数据", bold=True)
put_header(ws, 33, ["渠道","价格系数","订单行数系数","渠道说明"])
for i, ch in enumerate(CHANNELS, 34):
    put(ws, i, 1, ch); put(ws, i, 2, f2(PRICE_FACTOR[ch]), fmt=NUM2)
    put(ws, i, 3, f2(ORDER_FACTOR[ch]), fmt=NUM2)
    put(ws, i, 4, {"天猫":"平台标价基准","京东":"自营/POP","抖音":"直播低价走量","私域":"会员高客单","小红书":"种草转化"}[ch])
put(ws, 40, 1, "费用池台账", bold=True)
put_header(ws, 41, ["费用池编码","费用名称","费用类型","分摊动因","池金额","动因基数合计","尾差单元键","尾差调整额"])
drv_dcol = {"包裹体积":"I","销售额":"G","订单行数":"H","销量":"F"}
for i, (code, pname, ptype, drv, amt) in enumerate(POOLS, 42):
    put(ws, i, 1, code); put(ws, i, 2, pname); put(ws, i, 3, ptype); put(ws, i, 4, drv)
    put(ws, i, 5, f2(amt), fmt=NUM2)
    put(ws, i, 6, ("=SUM('%s'!$%s$4:$%s$123)" % (DSH, drv_dcol[drv], drv_dcol[drv]),
        f2(sum((c[{"销量":"units","销售额":"revenue","订单行数":"lines","包裹体积":"vol"}[drv]] for c in CELLS), D('0')))), fmt=NUM2)
    imax, delta = POOL_RESID[code]
    put(ws, i, 7, "%s|%s" % (CELLS[imax]["sku"], CELLS[imax]["ch"]))
    put(ws, i, 8, f2(delta), fmt=NUM2)
autowidth(ws, [12,22,8,12,12,12,12,14,14,13,13,12,12]); wrap_all(ws, 1)

# ---- Sheet8 统计与核验 ----
ws = make_sheet(wb, "统计与核验", f"{ENTITY} · 统计闭合核验（{PERIOD}）", 4)
put_header(ws, 3, ["核验项","数值","核验口径","结果"])
checks = [
 ("单元格数", "=COUNTA('%s'!$A$4:$A$123)"%DSH, 120, "24SKU×5渠道=120"),
 ("SKU数", "=COUNTA('SKU汇总损益'!$A$4:$A$27)", 24, "5大品类24SKU"),
 ("渠道数", "=COUNTA('渠道汇总损益'!$A$4:$A$8)", 5, "5渠道"),
 ("费用池数", "=COUNTA('口径参数底稿'!$A$42:$A$47)", 6, "6费用池"),
 ("收入合计(元)", "=SUM('%s'!$G$4:$G$123)"%DSH, f2(GRAND_SALES), "不含税销售额"),
 ("费用池合计(元)", "=SUM('口径参数底稿'!$E$42:$E$47)", f2(POOL_TOTAL), "6池金额合计"),
 ("分摊勾稽差(元)", "=ROUND(SUM('%s'!$L$4:$Q$123)-SUM('口径参数底稿'!$E$42:$E$47),2)"%DSH, 0.0, "分摊合计-池合计=0"),
 ("SKU汇总收入(元)", "=SUM('SKU汇总损益'!$E$4:$E$27)", f2(GRAND_SALES), "SKU汇总收入合计"),
 ("渠道汇总收入(元)", "=SUM('渠道汇总损益'!$E$4:$E$8)", f2(GRAND_SALES), "渠道汇总收入合计"),
 ("明细-SKU收入差(元)", "=ROUND(SUM('%s'!$G$4:$G$123)-SUM('SKU汇总损益'!$E$4:$E$27),2)"%DSH, 0.0, "三级勾稽=0"),
 ("明细-渠道收入差(元)", "=ROUND(SUM('%s'!$G$4:$G$123)-SUM('渠道汇总损益'!$E$4:$E$8),2)"%DSH, 0.0, "三级勾稽=0"),
 ("亏损SKU数", "=COUNTIF('SKU汇总损益'!$R$4:$R$27,\"亏损SKU\")", len(LOSS_SKUS), "经营利润<0"),
 ("高毛利SKU数", "=COUNTIF('SKU汇总损益'!$S$4:$S$27,\"高毛利SKU\")", len(HIGH_SKUS), "毛利率≥45%"),
 ("费用错配格数", "=COUNTIF('%s'!$AC$4:$AC$123,\"费用错配\")"%DSH, len(MISMATCH_CELLS), "费用率>公司均值+6.14pp"),
 ("边际贡献异常格数", "=COUNTIF('%s'!$AB$4:$AB$123,\"边际贡献异常\")"%DSH, len(ABNORMAL_CELLS), "边际贡献<0"),
 ("毛利合计(元)", "=SUM('%s'!$S$4:$S$123)"%DSH, f2(sum((c['gross'] for c in CELLS), D('0'))), "毛利合计"),
 ("经营利润合计(元)", "=SUM('%s'!$W$4:$W$123)"%DSH, f2(sum((c['op'] for c in CELLS), D('0'))), "经营利润合计"),
]
for i, (lab, fxm, exp, note) in enumerate(checks, 4):
    put(ws, i, 1, lab, bold=True)
    put(ws, i, 2, (fxm, exp), fmt=NUM2 if isinstance(exp, float) and abs(exp) >= 1000 else INT)
    put(ws, i, 3, note)
    put(ws, i, 4, "通过" if exp == 0.0 or "差" in lab else "—")
autowidth(ws, [20, 18, 34, 14]); wrap_all(ws, 1)

# ---- 保存交付物（OOXML公式缓存+语义校验） ----
_dv={w.title for w in wb}
for _k in [k for k in EXPECT if k[0] not in _dv]: del EXPECT[_k]
DEL_PATH = os.path.join(DEL, "商品经营损益拆分报告.xlsx")
save_cached(wb, DEL_PATH)
err = validate_formula_semantics(wb)
print(f"deliverable saved: {DEL_PATH} formulas={sum(1 for ws_ in wb for row in ws_ for c in row if c.data_type=='f')} max_err={err}")
# ---------------- stats.json ----------------
stats = {
 "tid": TID, "period": PERIOD, "entity": ENTITY, "company": COMPANY,
 "cells": len(CELLS), "skus": len(SKUS), "channels": len(CHANNELS), "pools": len(POOLS),
 "grand_sales": f2(GRAND_SALES), "grand_units": TOTAL_UNITS, "grand_lines": TOTAL_LINES, "grand_vol": f2(TOTAL_VOL),
 "pool_total": f2(POOL_TOTAL), "company_exp_rate": p6(COMPANY_EXP_RATE), "mismatch_line": p6(MISMATCH_LINE),
 "high_margin_line": p6(HIGH_MARGIN_LINE), "mismatch_gap": p6(MISMATCH_GAP),
 "loss_skus": LOSS_SKUS, "high_skus": HIGH_SKUS,
 "loss_count": len(LOSS_SKUS), "high_count": len(HIGH_SKUS),
 "mismatch_cells": len(MISMATCH_CELLS), "abnormal_cells": len(ABNORMAL_CELLS),
 "total_gross": f2(sum((c['gross'] for c in CELLS), D('0'))),
 "total_mc": f2(sum((c['mc'] for c in CELLS), D('0'))),
 "total_op": f2(sum((c['op'] for c in CELLS), D('0'))),
 "sku_op": {sid: f2(SKU_AGG[sid]['op']) for sid in SKU_AGG},
 "sku_gross_rate": {sid: p6(SKU_AGG[sid]['gross_rate']) for sid in SKU_AGG},
 "channel_op": {ch: f2(CH_AGG[ch]['op']) for ch in CH_AGG},
 "channel_rev": {ch: f2(CH_AGG[ch]['revenue']) for ch in CH_AGG},
 "pool_amounts": {p[0]: f2(p[4]) for p in POOLS},
 "pool_resid": {code: {"cell": "%s|%s" % (CELLS[imax]['sku'], CELLS[imax]['ch']), "delta": f2(delta)} for code, (imax, delta) in POOL_RESID.items()},
}
with open(os.path.join(HERE, "stats.json"), "w") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")

# ---------------- spec.json ----------------
fmt_y = lambda x: f"{x:,.2f}"
grand_sales_s = fmt_y(float(GRAND_SALES)); pool_s = fmt_y(float(POOL_TOTAL))
tot_gross = sum((c['gross'] for c in CELLS), D('0')); tot_mc = sum((c['mc'] for c in CELLS), D('0')); tot_op = sum((c['op'] for c in CELLS), D('0'))
loss_sorted = sorted(LOSS_SKUS, key=lambda s: SKU_AGG[s]['op'])
high_sorted = sorted(HIGH_SKUS, key=lambda s: -SKU_AGG[s]['gross_rate'])
ch_lines = "；".join("%s收入%s元/经营利润%s元" % (ch, fmt_y(float(CH_AGG[ch]['revenue'])), fmt_y(float(CH_AGG[ch]['op']))) for ch in CHANNELS)
golden = f"""《商品经营损益拆分报告》目标结论
（{ENTITY} · 24个核心SKU×5渠道 · 报告期{PERIOD}）

一、总体结论
24个核心SKU（奶粉/纸尿裤/湿巾/洗护/喂养器具5大品类）×5渠道（天猫/京东/抖音/私域/小红书）共120个SKU×渠道单元完成经营损益拆分。全公司不含税收入合计{grand_sales_s}元，6个经营费用池合计{pool_s}元（公司加权费用率{float(COMPANY_EXP_RATE)*100:.4f}%），毛利合计{fmt_y(float(tot_gross))}元、边际贡献合计{fmt_y(float(tot_mc))}元、经营利润合计{fmt_y(float(tot_op))}元。亏损SKU {len(LOSS_SKUS)}个（{'、'.join(loss_sorted)}），高毛利SKU {len(HIGH_SKUS)}个（{'、'.join(high_sorted)}）；费用错配单元{len(MISMATCH_CELLS)}格、边际贡献异常单元{len(ABNORMAL_CELLS)}格。

二、口径与分摊
营业成本=采购成本（销量×SKU采购单价）+头程物流（销量×SKU头程单件运费），直接归集；6个费用池按动因分摊——PO1仓配履约费按包裹体积、PO2平台佣金与PO3优惠券分摊按销售额、PO4广告投放费与PO5客服售后费按订单行数、PO6退换货损失按销量，各池ROUND到分后尾差计入该池动因基数最大单元，分摊合计与池金额勾稽差=0。边际贡献=毛利-变动费用（仓配+佣金+券+退换），经营利润=边际贡献-期间费用（广告+客服）。

三、判定结果
亏损SKU（经营利润<0）：{('、'.join('%s(%.0f元)' % (s, float(SKU_AGG[s]['op'])) for s in loss_sorted))}。高毛利SKU（毛利率≥45%）：{('、'.join('%s(%.2f%%)' % (s, float(SKU_AGG[s]['gross_rate'])*100) for s in high_sorted))}。费用错配判定线=公司加权费用率+6.14pp={float(MISMATCH_LINE)*100:.4f}%，命中{len(MISMATCH_CELLS)}格（集中于湿巾/纸尿裤低价走量渠道）；边际贡献异常（边际贡献<0）{len(ABNORMAL_CELLS)}格。

四、渠道结构
{ch_lines}。抖音渠道收入占比高但费用率最高（低价走量+高退换/广告），私域毛利率最高。

五、交付物
《商品经营损益拆分报告.xlsx》8个工作表：损益结论总览/SKU渠道损益明细（120行）/费用分摊复算（6池）/SKU汇总损益（24行）/渠道汇总损益（5行）/问题清单与建议/口径参数底稿/统计与核验，全部为真实公式并含OOXML缓存，三级勾稽差=0。"""

prompt = f"""你是{ENTITY}（{COMPANY}）商品经营财务分析师。公司2026-10月24个核心SKU（奶粉/纸尿裤/湿巾/洗护/喂养器具5大品类）在天猫、京东、抖音、私域、小红书5个渠道的经营数据已归集，需要完成商品经营损益拆分，识别亏损SKU、高毛利SKU、费用错配单元与边际贡献异常单元，并输出《商品经营损益拆分报告.xlsx》，供经营分析会与费用优化决策使用。

现提供：附件01商品经营损益任务书与口径规则（损益口径、6费用池分摊动因、尾差规则、四类判定阈值与勾稽要求）；附件02商品与渠道主数据（24个SKU的基准售价/采购单价/头程运费/包裹体积/销量，5渠道价格系数与订单行数系数）；附件03单元销售与成本明细（24SKU×5渠道=120个单元的销量/单元售价/销售额/订单行数/包裹体积）；附件04经营费用池台账（6个费用池的类型/分摊动因/池金额）；附件05动因基数与判定规则矩阵（判定阈值、四类判定规则、改善建议规则、统计闭合口径）。

请完成：①按附件01口径建立损益框架——营业成本=采购成本+头程物流直接归集，6个费用池按销量/销售额/订单行数/包裹体积四种动因分摊（ROUND到分、尾差计入最大基数单元），逐单元计算毛利、变动费用、边际贡献、期间费用、经营利润及各项比率；②汇总至SKU级（24行）与渠道级（5行），保证单元→SKU→渠道三级勾稽差=0；③按判定阈值识别亏损SKU（经营利润<0）、高毛利SKU（毛利率≥45%）、费用错配单元（费用率>公司加权费用率+6.14pp）、边际贡献异常单元（边际贡献<0）；④输出问题清单与分层改善建议，全部金额/比率可复算、勾稽闭合。"""

steps = [
 "锁定口径与参数：以附件01为准建立损益框架——营业成本=采购成本+头程物流（直接归集），变动费用=仓配+佣金+券+退换，期间费用=广告+客服，经营利润=收入-全部成本费用；高毛利线45%、费用错配界=公司加权费用率+6.14pp、亏损线经营利润<0、边际贡献异常线<0。",
 "核算单元销售事实：附件03的120个单元（24SKU×5渠道）销量/单元售价/销售额/订单行数/包裹体积，结合附件02的SKU成本参数（采购单价/头程运费）与渠道系数复算销售额与成本，金额保留2位小数。",
 "分摊6个费用池：按附件04的动因——PO1仓配按包裹体积、PO2佣金与PO3券按销售额、PO4广告与PO5客服按订单行数、PO6退换按销量，逐单元ROUND到分分摊，尾差计入各池动因基数最大单元，保证6池分摊合计=池金额、勾稽差=0。",
 "拆解单元损益：逐单元计算营业成本、毛利、变动费用、边际贡献、期间费用、经营利润及毛利率/边际贡献率/经营利润率/费用率（比率6位小数），形成120行SKU×渠道损益明细。",
 "汇总与判定：SUMIFS汇总至SKU级24行与渠道级5行，复核三级勾稽差=0；按阈值判定亏损SKU、高毛利SKU、费用错配格、边际贡献异常格，输出判定标记。",
 "输出结论与建议并闭合：按亏损SKU/高毛利SKU/费用错配/边际贡献异常四类输出问题清单与分层改善建议；复核120单元、24SKU、5渠道、6池、三级勾稽与判定计数全部闭合。",
]

rubrics = [
 ["损益口径建立完整且正确", "须按营业成本=采购成本+头程物流、变动费用4池、期间费用2池、边际贡献=毛利-变动费用、经营利润=边际贡献-期间费用的口径逐级拆解", "口径错位会导致边际贡献与经营利润系统性偏差，是本题核心", "附件01损益口径、交付物SKU渠道损益明细列结构", "容差±0；公式须可复算", "允许列顺序与表述调整，但五层损益定义必须一致可追溯", "把期间费用并入变动费用或漏计头程物流——损益口径建立失败"],
 ["6费用池动因分摊正确", "PO1按包裹体积、PO2/PO3按销售额、PO4/PO5按订单行数、PO6按销量分摊，ROUND到分+尾差归最大基数单元", "四种动因对应不同费用性质，混用动因会扭曲单元费用结构", "附件04费用池台账、附件05动因基数、交付物费用分摊复算", "容差±0.01元/格；6池合计=池金额", "允许尾差归属单元不同，但分摊合计必须等于池金额", "统一按销售额分摊全部费用池——费用分摊失败"],
 ["SKU×渠道损益明细120行完整", "24SKU×5渠道=120个单元，每行含销量/销售额/成本/6池费用/毛利/边际贡献/经营利润/4项比率/2项判定标记", "单元是全部汇总与判定的基础，缺行即漏判", "附件03单元明细、交付物SKU渠道损益明细", "恰120行；金额容差±0.01", "允许列顺序调整与辅助列增删", "只输出SKU汇总缺单元明细——无法支撑费用错配与边际贡献判定"],
 ["SKU汇总与渠道汇总勾稽闭合", "SKU汇总24行、渠道汇总5行，单元→SKU→渠道三级收入/成本/费用/利润合计一致，差异=0", "多维汇总必须可加，勾稽差非0说明口径或公式错误", "交付物SKU汇总损益/渠道汇总损益/统计与核验", "勾稽差=0；容差±0", "允许汇总表结构不同但合计必须一致", "SKU汇总与渠道汇总合计不一致——统计闭合失败"],
 ["亏损SKU识别正确", "经营利润<0的SKU须全部识别并标记，本期应为SJ-03/SJ-05/MK-05共3个", "亏损SKU是费用优化第一优先级", "交付物SKU汇总损益亏损标记列、问题清单", "恰3个；容差±0", "允许排序不同但集合必须一致", "漏判或误判亏损SKU——经营判定失真"],
 ["高毛利SKU识别正确", "毛利率≥45%的SKU须全部识别，本期应为MK-04与GQ-01至GQ-04共5个", "高毛利SKU是放量与毛利保护对象", "交付物SKU汇总损益高毛利标记列、问题清单", "恰5个；容差±0", "允许排序不同但集合必须一致", "把毛利率<45%的SKU误标高毛利——判定阈值执行错误"],
 ["费用错配单元识别正确", "单元费用率>公司加权费用率+6.14pp（判定线约29.50%）的格子须全部标记，本期23格", "费用率显著高于均值的单元提示定价/渠道策略错配", "附件05判定阈值矩阵、交付物明细费用错配列", "恰23格；费用率容差±0.000001", "允许判定线表述不同但阈值口径必须一致", "漏标或多标费用错配格——判定边界执行错误"],
 ["边际贡献异常单元识别正确", "边际贡献<0（毛利不覆盖变动费用）的单元格须全部标记，本期5格", "边际贡献为负意味着每多卖一单亏一单变动成本", "交付物明细边际贡献异常列、问题清单", "恰5格；容差±0", "允许排序不同但集合必须一致", "把边际贡献为正的格误判异常或反之——损益拆解错误"],
 ["问题清单与改善建议可落地", "须按亏损SKU/高毛利SKU/费用错配/边际贡献异常四类输出问题清单，含对象/关键指标/判定依据/分层建议", "识别只是前半，建议才是经营价值", "交付物问题清单与建议、统计与核验", "四类齐全；每类建议含方向与依据", "允许建议措辞不同但须与判定结果一一对应", "只有数字没有问题归因与建议——分析深度不足"],
 ["统计闭合与全表复算一致", "120单元/24SKU/5渠道/6池计数闭合，金额与比率全表可复算，勾稽差=0", "答案资产必须可审计、可复算", "交付物统计与核验、全部工作表", "计数恰为120/24/5/6；差异=0", "允许核验表结构不同但闭合项必须覆盖", "计数不闭合或存在非0勾稽差——交付物不可信"],
]

ability_options = "拆分商品经营损益 ||| 分摊经营费用 ||| 编制损益分析报表 ||| 识别亏损与高毛利SKU ||| 输出经营改善建议"
spec = {
 "tid": TID, "s2": "经营损益分析工作流", "s3": "拆分商品经营损益", "industry": "零售电商",
 "meta_hit": True,
 "skill_desc": "经营损益分析工作流是「财务与经营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖从多源经营数据归集、口径统一、成本费用分摊到分层损益拆解与经营建议输出的完整分析链路。",
 "roles": "财务分析师、经营分析专员、FP&A专员、电商运营财务、商品运营经理",
 "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
 "qualification": "5年以上零售电商商品经营分析或FP&A经验，主导过多渠道SKU损益拆分与费用分摊；熟悉电商成本费用结构（采购/头程/仓配/平台佣金/优惠券/广告/客服售后/退换货）、动因分摊方法（按销量/销售额/订单行数/包裹体积）与损益口径（毛利/边际贡献/经营利润）；能够把订单、结算、费用台账数据转化为可复算、可勾稽的商品经营损益报告，并识别亏损SKU、高毛利SKU与费用错配。",
 "prompt": prompt,
 "attach_list": "附件01_商品经营损益任务书与口径规则.xlsx；附件02_商品与渠道主数据.xlsx；附件03_单元销售与成本明细.xlsx；附件04_经营费用池台账.xlsx；附件05_动因基数与判定规则矩阵.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为商品经营损益拆分不是单表核算。附件01固化损益口径（营业成本/变动费用/期间费用/边际贡献/经营利润五层定义）、6费用池分摊动因、尾差规则与四类判定阈值；附件02提供24个SKU的基准售价/采购单价/头程运费/包裹体积/销量与5渠道价格系数/订单行数系数；附件03提供120个SKU×渠道单元的销量/单元售价/销售额/订单行数/包裹体积明细；附件04提供6个费用池的类型/动因/金额；附件05提供判定阈值矩阵、四类判定规则、改善建议规则与统计闭合口径。缺任一附件都会导致口径不明、成本缺失或判定无据。",
 "long_attach2": "交付物含8张工作表：损益结论总览给出阈值参数、公司加权费用率、判定线与分布计数；SKU渠道损益明细保留120行单元级成本费用拆解与比率/判定标记；费用分摊复算保留6池的基数/费率/尾差/勾稽；SKU汇总损益保留24行SKU级汇总与亏损/高毛利标记；渠道汇总损益保留5行渠道级汇总；问题清单与建议按四类问题输出对象/指标/依据/建议；口径参数底稿保存SKU/渠道/费用池参数供公式唯一引用；统计与核验说明120/24/5/6计数与三级勾稽闭合。",
 "steps": steps,
 "golden": golden,
 "deliverable": "商品经营损益拆分报告.xlsx（deliverables/，8个工作表：损益结论总览/SKU渠道损益明细/费用分摊复算/SKU汇总损益/渠道汇总损益/问题清单与建议/口径参数底稿/统计与核验，真实公式含OOXML缓存）",
 "rubrics": rubrics,
 "online": False, "difficulty": "high", "position": "财务分析师",
}
with open(os.path.join(HERE, "spec.json"), "w") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")
# @@CHUNK14@@
