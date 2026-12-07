#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467471695652 新兴市场试价税差专项（棉朵BloomBaby 12 SKU×3市场×2渠道）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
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

TID = "7709037467471695652"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PRICE_FREEZE = date(2026, 12, 15)          # 2027年货节前试价价盘冻结日
REPORT_DATE = date(2026, 12, 20)           # 专项核对报告基准日
MARKETS = ["加拿大", "新加坡", "阿联酋"]
CHANNELS = ["跨境平台", "独立站"]
# 偏离率档位：<=3%一致；>3%-8%轻度偏离；>8%-15%显著偏离；>15%严重偏离
DEV_OK, DEV_LIGHT, DEV_SIGNIFICANT = Decimal("0.03"), Decimal("0.08"), Decimal("0.15")
MARGIN_TOL = Decimal("0.03")               # 目标毛利率容差3个百分点
SPREAD_OK, SPREAD_WARN = Decimal("0.05"), Decimal("0.10")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def fnum(x): return float(x)
def pct6(x): return f"{float(x)*100:.6f}%"
def fmt_money(x): return f"{money(x):,.2f}"
def dt_iso(x): return x.isoformat()

# SKU输入：id,名称,类目,单件成本CNY,目标毛利率,最低毛利率,人民币锚定零售价
SKU_ROWS = [
 ("SKU-01","婴幼儿配方奶粉1段800g","奶粉",126.00,0.38,0.33,218.00),
 ("SKU-02","婴幼儿配方奶粉2段800g","奶粉",122.00,0.37,0.32,208.00),
 ("SKU-03","纸尿裤NB68片","纸尿裤",58.00,0.35,0.30,99.00),
 ("SKU-04","纸尿裤L52片","纸尿裤",64.00,0.35,0.30,109.00),
 ("SKU-05","婴儿湿巾80抽×6包","湿巾",32.00,0.34,0.29,59.00),
 ("SKU-06","婴儿洗发沐浴露500ml","洗护",36.00,0.36,0.31,69.00),
 ("SKU-07","婴儿润肤乳200ml","洗护",42.00,0.37,0.32,79.00),
 ("SKU-08","PPSU奶瓶240ml","喂养器具",45.00,0.36,0.31,86.00),
 ("SKU-09","硅胶辅食勺套装","喂养器具",18.00,0.33,0.28,34.00),
 ("SKU-10","婴儿辅食米粉400g","辅食",39.00,0.35,0.30,72.00),
 ("SKU-11","儿童保温杯350ml","喂养器具",52.00,0.36,0.31,98.00),
 ("SKU-12","婴儿理发器","护理电器",78.00,0.38,0.33,148.00),
]
# 市场×渠道模拟税制规则：市场,渠道,币种,税种,税率,标价口径,平台代收,汇率CNY/单位,
# 平台佣金率,支付费率,消费者运费附加费,商家物流成本,渠道权重
RULE_ROWS = [
 ("加拿大","跨境平台","CAD","销售税",0.13,"税外","是",5.28,0.130,0.018,5.90,4.80,0.60),
 ("加拿大","独立站","CAD","销售税",0.13,"税外","否",5.28,0.025,0.029,6.50,5.10,0.40),
 ("新加坡","跨境平台","SGD","GST",0.09,"含税","是",5.42,0.120,0.016,4.20,3.60,0.65),
 ("新加坡","独立站","SGD","GST",0.09,"含税","否",5.42,0.025,0.028,4.50,3.90,0.35),
 ("阿联酋","跨境平台","AED","VAT",0.05,"含税","是",1.96,0.110,0.015,14.00,12.00,0.55),
 ("阿联酋","独立站","AED","VAT",0.05,"含税","否",1.96,0.020,0.026,15.00,13.00,0.45),
]
# 试价因子：模拟价盘中的主动价格测试点；未列示SKU×市场为1.00。
TEST_FACTOR = {
 ("SKU-01","新加坡"):0.94, ("SKU-02","新加坡"):1.02, ("SKU-06","新加坡"):0.92, ("SKU-10","新加坡"):0.92,
 ("SKU-03","阿联酋"):1.08, ("SKU-08","阿联酋"):1.08,
 ("SKU-04","加拿大"):1.06, ("SKU-11","加拿大"):1.06,
 ("SKU-05","新加坡"):0.86, ("SKU-12","新加坡"):0.83,
 ("SKU-07","加拿大"):0.95, ("SKU-07","新加坡"):1.02, ("SKU-09","阿联酋"):1.12,
}
MARKET_FACTOR = {"加拿大":1.06, "新加坡":1.04, "阿联酋":1.10}
CHANNEL_FACTOR = {"跨境平台":1.00, "独立站":1.04}

# ---------- 输入规则与逐行经济学实算 ----------
def rule_derived(row):
    market,channel,currency,tax_type,tax_rate,basis,collect,fx,comm,pay,ship,logistic,weight = row
    r,fxd,commd,payd,shipd,logd,wd = map(D, (tax_rate,fx,comm,pay,ship,logistic,weight))
    inclusive = basis == "含税"
    den = D(1) + r if inclusive else D(1)
    grossmult = D(1) if inclusive else D(1) + r
    coef = (D(1) / den) * (D(1) - commd) - payd * grossmult
    fixed = shipd / den - payd * grossmult * shipd - logd
    return dict(market=market,channel=channel,currency=currency,tax_type=tax_type,tax_rate=r,
                basis=basis,collect=collect,fx=fxd,commission=commd,payment=payd,ship=shipd,
                logistic=logd,weight=wd,inclusive=inclusive,coef=coef,fixed=fixed,
                weighted_coef=coef*wd,weighted_fixed=fixed*wd,key=f"{market}|{channel}")

RULES = {(r["market"],r["channel"]):r for r in map(rule_derived,RULE_ROWS)}
SKUS = []
for row in SKU_ROWS:
    sid,name,cat,cost,target,minmargin,anchor = row
    SKUS.append(dict(id=sid,name=name,category=cat,cost=money(cost),target=D(target),
                     min_margin=D(minmargin),anchor=money(anchor)))
SKU_MAP = {s["id"]:s for s in SKUS}

LINES = []
line_no = 0
for si,s in enumerate(SKUS):
    for mi,market in enumerate(MARKETS):
        for ci,channel in enumerate(CHANNELS):
            q = RULES[(market,channel)]
            line_no += 1
            noise = D(1) + D((si*7 + mi*3 + ci*2) % 5 - 2) * D("0.008")
            basis_mult = (D(1) + q["tax_rate"]) if q["inclusive"] else D(1)
            test_factor = D(TEST_FACTOR.get((s["id"],market),1.0))
            raw_price = (s["anchor"] / q["fx"] * D(MARKET_FACTOR[market]) * D(CHANNEL_FACTOR[channel])
                         * basis_mult * noise * test_factor)
            price = money(raw_price)
            den = D(1) + q["tax_rate"] if q["inclusive"] else D(1)
            grossmult = D(1) if q["inclusive"] else D(1) + q["tax_rate"]
            net_merch = money(price / den)
            net_ship = money(q["ship"] / den)
            if q["inclusive"]:
                tax_local = money(price + q["ship"] - net_merch - net_ship)
            else:
                tax_local = money((price + q["ship"]) * q["tax_rate"])
            platform_tax = tax_local if q["collect"] == "是" else D("0.00")
            merchant_tax = money(tax_local - platform_tax)
            tax_cny = money(tax_local * q["fx"])
            platform_tax_cny = money(platform_tax * q["fx"])
            merchant_tax_cny = money(tax_cny - platform_tax_cny)
            commission = money(net_merch * q["commission"])
            gross_payment = (price + q["ship"]) * grossmult
            payment = money(gross_payment * q["payment"])
            net_local = money(net_merch + net_ship - commission - payment - q["logistic"])
            net_cny = money(net_local * q["fx"])
            margin = (net_cny - s["cost"]) / net_cny
            weighted_net = money(net_cny * q["weight"])
            weighted_price = money(price * q["weight"])
            LINES.append(dict(line_id=f"P-{line_no:04d}",key=f"{s['id']}|{market}|{channel}",
                sku=s["id"],name=s["name"],category=s["category"],market=market,channel=channel,
                currency=q["currency"],tax_type=q["tax_type"],tax_rate=q["tax_rate"],basis=q["basis"],
                collect=q["collect"],fx=q["fx"],price=price,ship=q["ship"],net_merch=net_merch,
                net_ship=net_ship,tax_local=tax_local,platform_tax=platform_tax,merchant_tax=merchant_tax,
                tax_cny=tax_cny,platform_tax_cny=platform_tax_cny,merchant_tax_cny=merchant_tax_cny,
                commission_rate=q["commission"],commission=commission,payment_rate=q["payment"],
                payment=payment,logistic=q["logistic"],net_local=net_local,net_cny=net_cny,
                cost=s["cost"],margin=margin,weight=q["weight"],weighted_net=weighted_net,
                weighted_price=weighted_price,test_factor=test_factor))

def dev_band(dev):
    a = abs(D(dev))
    if a <= DEV_OK: return "一致"
    if a <= DEV_LIGHT: return "轻度偏离"
    if a <= DEV_SIGNIFICANT: return "显著偏离"
    return "严重偏离"

def margin_status(margin,target,minmargin):
    m = D(margin)
    if m < minmargin: return "毛利失守"
    if m < target - MARGIN_TOL: return "低于目标"
    if m > target + MARGIN_TOL: return "高于目标"
    return "目标一致"

COMBOS = []
for si,s in enumerate(SKUS):
    vals = []
    for market in MARKETS:
        lines = [l for l in LINES if l["sku"] == s["id"] and l["market"] == market]
        assert len(lines) == 2
        q0 = RULES[(market,"跨境平台")]; q1 = RULES[(market,"独立站")]
        comp_net = sum((l["weighted_net"] for l in lines), D("0.00"))
        weighted_price = sum((l["weighted_price"] for l in lines), D("0.00"))
        coef = q0["weighted_coef"] + q1["weighted_coef"]
        fixed = q0["weighted_fixed"] + q1["weighted_fixed"]
        vals.append((market,comp_net,weighted_price,coef,fixed,lines))
    bench = sum((v[1] for v in vals), D("0.00")) / D(3)
    for market,comp_net,weighted_price,coef,fixed,lines in vals:
        dev = (comp_net - bench) / bench
        band = dev_band(dev)
        margin = (comp_net - s["cost"]) / comp_net
        mstatus = margin_status(margin,s["target"],s["min_margin"])
        target_net = money(s["cost"] / (D(1) - s["target"]))
        fx = RULES[(market,"跨境平台")]["fx"]
        target_local = money(target_net / fx)
        suggested_exact = (target_local - fixed) / coef
        suggested = money(suggested_exact)
        adjust = (suggested - weighted_price) / weighted_price
        action = ("立即重定价" if band == "严重偏离" else "复核后调价" if band == "显著偏离"
                  else "先保毛利" if mstatus == "毛利失守" else "保留试价")
        COMBOS.append(dict(key=f"{s['id']}|{market}",sku=s["id"],name=s["name"],category=s["category"],
            market=market,currency=lines[0]["currency"],fx=fx,tax_rate=lines[0]["tax_rate"],basis=lines[0]["basis"],
            comp_net=comp_net,bench=bench,dev=dev,abs_dev=abs(dev),band=band,cost=s["cost"],margin=margin,
            target=s["target"],min_margin=s["min_margin"],margin_gap=margin-s["target"],margin_status=mstatus,
            coef=coef,fixed=fixed,target_net=target_net,target_local=target_local,suggested_exact=suggested_exact,
            suggested=suggested,current_price=weighted_price,adjust=adjust,action=action,lines=lines,sku_index=si))

SKU_REVIEW = []
for si,s in enumerate(SKUS):
    rows = [c for c in COMBOS if c["sku"] == s["id"]]
    assert len(rows) == 3
    nets = [r["comp_net"] for r in rows]
    margins = [r["margin"] for r in rows]
    spread = max(margins) - min(margins)
    consistency = "一致" if spread <= SPREAD_OK else "需复核" if spread <= SPREAD_WARN else "失衡"
    severe = sum(1 for r in rows if r["band"] == "严重偏离")
    significant = sum(1 for r in rows if r["band"] == "显著偏离")
    below_min = sum(1 for r in rows if r["margin_status"] == "毛利失守")
    priority = ("P1立即调价" if severe > 0 or spread > SPREAD_WARN else
                "P2复核调价" if significant > 0 or spread > SPREAD_OK or below_min > 0 else "P3保留试价")
    max_abs = max(r["abs_dev"] for r in rows)
    worst = max(rows,key=lambda r: r["abs_dev"])
    rec = (f"{s['id']}最高偏离为{worst['market']}{pct6(worst['dev'])}，毛利率离散度{pct6(spread)}；"
           f"建议按{priority}处理，先复核{worst['market']}试价与税制口径，再将建议零售价同步到两渠道。")
    SKU_REVIEW.append(dict(sku=s["id"],name=s["name"],category=s["category"],rows=rows,nets=nets,
        margins=margins,margin_spread=spread,consistency=consistency,severe=severe,significant=significant,
        below_min=below_min,priority=priority,max_abs=max_abs,worst=worst,recommendation=rec,
        net_gap=max(nets)-min(nets)))

# ---------- 汇总与输入边界断言 ----------
BAND_CNT = Counter(c["band"] for c in COMBOS)
MARGIN_CNT = Counter(c["margin_status"] for c in COMBOS)
CONSIST_CNT = Counter(r["consistency"] for r in SKU_REVIEW)
PRIORITY_CNT = Counter(r["priority"] for r in SKU_REVIEW)
ACTION_CNT = Counter(c["action"] for c in COMBOS)
COMP_NET_TOTAL = sum((c["comp_net"] for c in COMBOS), D("0.00"))
LINE_WEIGHTED_TOTAL = sum((l["weighted_net"] for l in LINES), D("0.00"))
TAX_CNY_TOTAL = sum((l["tax_cny"] for l in LINES), D("0.00"))
PLATFORM_TAX_TOTAL = sum((l["platform_tax_cny"] for l in LINES), D("0.00"))
MERCHANT_TAX_TOTAL = sum((l["merchant_tax_cny"] for l in LINES), D("0.00"))
assert len(SKUS) == 12 and len(LINES) == 72 and len(COMBOS) == 36 and len(SKU_REVIEW) == 12
assert sum(BAND_CNT.values()) == 36 and sum(MARGIN_CNT.values()) == 36
assert sum(CONSIST_CNT.values()) == 12 and sum(PRIORITY_CNT.values()) == 12
assert COMP_NET_TOTAL == LINE_WEIGHTED_TOTAL
assert TAX_CNY_TOTAL == PLATFORM_TAX_TOTAL + MERCHANT_TAX_TOTAL
for market in MARKETS:
    assert sum(RULES[(market,c)]["weight"] for c in CHANNELS) == D("1.0")
# 判定值不得贴近阈值，避免浮点边界歧义。
for c in COMBOS:
    for b in (DEV_OK,DEV_LIGHT,DEV_SIGNIFICANT):
        assert abs(c["abs_dev"] - b) > D("0.0001"), (c["key"],c["abs_dev"],b)
    assert c["coef"] > 0 and c["current_price"] > 0 and c["comp_net"] > 0
for r in SKU_REVIEW:
    for b in (SPREAD_OK,SPREAD_WARN):
        assert abs(r["margin_spread"] - b) > D("0.0001"), (r["sku"],r["margin_spread"],b)
print("inputs lines=72 combos=36 sku=12")
print("bands",dict(BAND_CNT),"margin",dict(MARGIN_CNT),"consistency",dict(CONSIST_CNT),"priority",dict(PRIORITY_CNT))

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
def xmatch(value,criteria):
    if isinstance(criteria,str) and len(criteria) >= 2 and criteria[:2] in (">=","<=","<>"):
        try: target=float(criteria[2:])
        except ValueError: return False
        if criteria[:2] == ">=": return float(value) >= target
        if criteria[:2] == "<=": return float(value) <= target
        return value != criteria[2:]
    if isinstance(criteria,str) and criteria[:1] in (">","<"):
        try: target=float(criteria[1:])
        except ValueError: return False
        return float(value) > target if criteria[0] == ">" else float(value) < target
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if xmatch(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xmatch(values[i],criterion) for values,criterion in zip(ranges,criteria)))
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
    return max_error,len(formulas)

# ---------- attachments ----------
# 附件01：试价专项任务书与税制口径
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"专项任务书",f"{ENTITY} · 新兴市场试价税差专项任务书",["项目","内容"],[
 ["专项主体",f"{COMPANY}（品牌：{ENTITY}）跨境业务"],["专项性质","2027年货节前新兴市场进入前试价税差专项，不是成熟市场月结复盘"],
 ["试点市场","加拿大、新加坡、阿联酋3个拟试点市场"],["渠道范围","跨境平台与独立站2个渠道"],
 ["SKU范围","12个试价SKU，覆盖奶粉、纸尿裤、湿巾、洗护、喂养器具、辅食、护理电器"],
 ["价盘冻结日",PRICE_FREEZE.isoformat()],["报告基准日",REPORT_DATE.isoformat()],
 ["核心输出","新兴市场试价税差专项报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,110])
sheet_table(wb,"税后实收口径",f"{ENTITY} · 税后实收统一折算口径",["口径项","规则","说明"],[
 ["税前商品净销售","含税标价：商品标价÷(1+税率)；税外标价：商品标价本身","先区分含税与税外口径，再剔除间接税"],
 ["税前运费净额","运费附加费与商品同税基，按同一标价口径剔税","运费是消费者支付的收入性附加费"],
 ["税额","含税口径：标价+运费-税前商品净销售-税前运费净额；税外口径：(标价+运费)×税率","税额本地币种保留2位"],
 ["平台代收税额","平台代收标记为是时等于税额，否则为0","平台代收只改变税款现金流路径，不增加商家税后实收"],
 ["商家申报税额","税额-平台代收税额","独立站全部由商家申报缴纳"],
 ["平台佣金","税前商品净销售×平台佣金率","佣金以税前商品净销售为基数"],
 ["支付手续费","消费者总支付额×支付费率；税外口径消费者总支付额含税额","支付费率按市场×渠道规则表取值"],
 ["税后实收本地","税前商品净销售+税前运费净额-平台佣金-支付手续费-商家物流成本","本地币种金额保留2位"],
 ["税后实收人民币","税后实收本地×汇率","全市场统一折算人民币后比较"],
 ["渠道组合税后实收","同一SKU×市场下两渠道税后实收人民币按渠道权重加权","渠道权重合计必须等于1"]],
 [18,62,66])
sheet_table(wb,"排除边界",f"{ENTITY} · 试价专项排除边界",["边界项","处理方式","原因"],[
 ["成熟市场月度成交复盘","不纳入本题","本专项只覆盖新兴市场进入前模拟价盘"],
 ["真实订单退款与平台结算差异","不纳入本题","2027年货节前尚无真实成交样本"],
 ["关税与进口头程分摊","不纳入税后实收公式","本专项聚焦VAT/GST/销售税口径、汇率与物流附加费"],
 ["所得税与转让定价","不纳入本题","不属于跨区域零售间接税试价核对"],
 ["本地仓尾程差异","以商家物流成本输入代替","试价阶段只使用模拟物流附加费"],
 ["价格促销券","不纳入本题","避免与税制差异混淆"]],[22,62,62])
wb.save(os.path.join(ATT,"附件01_试价专项任务书与税制口径.xlsx"))

# 附件02：试价SKU与成本目标台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU成本目标",f"{ENTITY} · 12个试价SKU成本与毛利目标台账",
 ["SKU","SKU名称","类目","单件成本CNY","目标毛利率","最低毛利率","人民币锚定零售价"],
 [[s["id"],s["name"],s["category"],f2(s["cost"]),float(s["target"]),float(s["min_margin"]),f2(s["anchor"])] for s in SKUS],
 [12,28,14,14,12,12,16],{4:NUM2,5:PCT6,6:PCT6,7:NUM2},
 ["单件成本为试价核算用人民币成本；目标毛利率用于建议零售价测算；最低毛利率为毛利失守线。"])
sheet_table(wb,"试价因子说明",f"{ENTITY} · 主动试价因子台账",["SKU","市场","试价因子","试价意图"],
 [[sku,market,factor,"主动价格测试点；1.00为基准试价"] for (sku,market),factor in sorted(TEST_FACTOR.items())]+
 [[s["id"],m,1.00,"基准试价"] for s in SKUS for m in MARKETS if (s["id"],m) not in TEST_FACTOR],
 [12,12,12,62],{3:INTG},
 ["试价因子是输入假设，不是核对结果；价盘最终标价另见03。"])
sheet_table(wb,"类目口径",f"{ENTITY} · 类目覆盖与成本口径",["类目","覆盖说明","成本口径"],[
 ["奶粉","2个配方奶SKU","单件采购与入库成本，不含跨境尾程"],
 ["纸尿裤","2个尺码SKU","单件采购与入库成本，不含跨境尾程"],
 ["湿巾","1个组合装SKU","单件采购与入库成本，不含跨境尾程"],
 ["洗护","2个洗护SKU","单件采购与入库成本，不含跨境尾程"],
 ["喂养器具","3个器具SKU","单件采购与入库成本，不含跨境尾程"],
 ["辅食","1个米粉SKU","单件采购与入库成本，不含跨境尾程"],
 ["护理电器","1个理发器SKU","单件采购与入库成本，不含跨境尾程"]],[16,44,66])
wb.save(os.path.join(ATT,"附件02_试价SKU与成本目标台账.xlsx"))

# 附件03：新兴市场模拟价盘
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"模拟价盘明细",f"{ENTITY} · 12SKU×3市场×2渠道模拟价盘",
 ["价盘键","SKU","市场","渠道","币种","标价口径","试价标价","试价因子","价盘说明"],
 [[l["key"],l["sku"],l["market"],l["channel"],l["currency"],l["basis"],f2(l["price"]),float(l["test_factor"]),
   "2027年货节前模拟试价；非真实成交"] for l in LINES],
 [30,12,12,12,10,12,12,12,42],{7:NUM2,8:INTG},
 ["试价标价为商品货架价，币种随行；运费附加费、汇率与物流成本见04。"])
sheet_table(wb,"渠道权重",f"{ENTITY} · 试点渠道组合权重",["市场","渠道","渠道权重","权重说明"],
 [[m,c,float(RULES[(m,c)]["weight"]),"试价阶段预计订单结构，用于组合税后实收"] for m in MARKETS for c in CHANNELS],
 [12,14,12,62],{3:PCT6},
 ["同一市场两渠道权重合计=1；权重是组合口径输入，不是销量结果。"])
sheet_table(wb,"价盘边界",f"{ENTITY} · 模拟价盘边界",["项目","说明"],[
 ["价盘性质","进入前模拟价盘，不代表真实订单或成熟市场月度结算"],
 ["冻结日",PRICE_FREEZE.isoformat()],["价格单位","商品货架价以当地币种列示；人民币仅在交付物统一折算"],
 ["渠道差异","跨境平台与独立站可有不同货架价、佣金率、支付费率和物流成本"],
 ["结果隔离","本附件不提供税差偏离率、毛利率或建议零售价结果"]],[22,100])
wb.save(os.path.join(ATT,"附件03_新兴市场模拟价盘.xlsx"))

# 附件04：税制汇率物流规则表
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"市场渠道税制",f"{ENTITY} · 新兴市场模拟税制与渠道规则",
 ["规则键","市场","渠道","币种","税种","税率","标价口径","平台代收","汇率CNY","平台佣金率","支付费率","运费附加费","商家物流成本","渠道权重"],
 [[q["key"],q["market"],q["channel"],q["currency"],q["tax_type"],float(q["tax_rate"]),q["basis"],q["collect"],float(q["fx"]),
   float(q["commission"]),float(q["payment"]),f2(q["ship"]),f2(q["logistic"]),float(q["weight"])] for q in RULES.values()],
 [24,12,12,8,12,10,10,10,10,12,10,12,14,12],
 {6:PCT6,9:NUM2,10:PCT6,11:PCT6,12:NUM2,13:NUM2,14:PCT6},
 ["税率为试价内置模拟规则；汇率为一单位外币折人民币；平台代收只影响税款申报路径。"])
sheet_table(wb,"定价系数推导",f"{ENTITY} · 建议零售价测算系数推导",["规则键","价格系数","固定净收项","加权价格系数","加权固定项","推导说明"],
 [[q["key"],float(q["coef"]),float(q["fixed"]),float(q["weighted_coef"]),float(q["weighted_fixed"]),
   "价格系数与固定净收项由税率、标价口径、佣金率、支付费率、运费附加费和物流成本推导"] for q in RULES.values()],
 [24,14,14,14,14,90],{2:INTG,3:INTG,4:INTG,5:INTG},
 ["系数用于反解目标毛利率下的建议零售价；不是SKU核对结果。"])
sheet_table(wb,"税制情景说明",f"{ENTITY} · 三市场两渠道税制情景",["市场","渠道","情景说明"],[
 ["加拿大","跨境平台","销售税税外标价，平台代收；运费附加费计入税基"],
 ["加拿大","独立站","销售税税外标价，商家自行申报；支付费率高于平台"],
 ["新加坡","跨境平台","GST含税标价，平台代收；渠道权重较高"],
 ["新加坡","独立站","GST含税标价，商家自行申报；支付费率高于平台"],
 ["阿联酋","跨境平台","VAT含税标价，平台代收；物流附加费绝对额较高"],
 ["阿联酋","独立站","VAT含税标价，商家自行申报；订单结构权重低于平台"]],[12,14,92])
wb.save(os.path.join(ATT,"附件04_税制汇率物流规则表.xlsx"))

# 附件05：偏离率毛利判定与统计口径
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"偏离率判定矩阵",f"{ENTITY} · 跨区域税差偏离率判定矩阵",["档位","判定规则","处置含义"],[
 ["一致","绝对偏离率≤3%","跨区域税后实收基本一致，可保留试价"],
 ["轻度偏离","3%<绝对偏离率≤8%","记录差异原因，进入常规复核"],
 ["显著偏离","8%<绝对偏离率≤15%","复核税制口径、汇率与渠道费用后调价"],
 ["严重偏离","绝对偏离率>15%","立即重定价并冻结扩量投放"],
 ["基准口径","三区基准=同一SKU三个市场组合税后实收人民币均值","偏离率=(市场组合税后实收-三区基准)/三区基准"]],
 [14,52,70])
sheet_table(wb,"毛利复核矩阵",f"{ENTITY} · 毛利一致性复核矩阵",["项目","判定规则","输出"],[
 ["目标一致","目标毛利率-3pp≤毛利率≤目标毛利率+3pp","市场格毛利率状态"],
 ["低于目标","毛利率<目标毛利率-3pp且不低于最低毛利率","市场格毛利率状态"],
 ["高于目标","毛利率>目标毛利率+3pp","市场格毛利率状态"],
 ["毛利失守","毛利率<最低毛利率","市场格毛利率状态并优先保毛利"],
 ["SKU毛利一致","三市场毛利率离散度≤5pp","SKU级一致性"],
 ["SKU需复核","5pp<三市场毛利率离散度≤10pp","SKU级一致性"],
 ["SKU失衡","三市场毛利率离散度>10pp","SKU级一致性"]],[18,62,58])
sheet_table(wb,"建议零售价规则",f"{ENTITY} · 试点市场建议零售价测算规则",["步骤","规则","说明"],[
 ["目标税后实收","目标税后实收人民币=单件成本÷(1-目标毛利率)","按SKU成本目标计算"],
 ["目标本地实收","目标税后实收人民币÷市场汇率","统一折回市场当地币种"],
 ["反解标价","建议零售价=(目标本地实收-加权固定项)÷加权价格系数","加权系数由两渠道规则按权重合成"],
 ["金额精度","金额Decimal+ROUND_HALF_UP保留2位","百分比保留6位小数"],
 ["调价幅度","(建议零售价-现行加权试价)/现行加权试价","现行加权试价按渠道权重合成"]],[16,66,64])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合与勾稽口径",["项目","闭合规则","期望"],[
 ["价盘明细","12SKU×3市场×2渠道","72行"],
 ["区域组合","12SKU×3市场","36行"],
 ["SKU复核","12SKU","12行"],
 ["偏离档位","一致+轻度+显著+严重","合计36"],
 ["毛利状态","目标一致+低于目标+高于目标+毛利失守","合计36"],
 ["毛利一致性","一致+需复核+失衡","合计12"],
 ["优先级","P1+P2+P3","合计12"],
 ["渠道权重","同市场两渠道权重合计","1.000000"],
 ["税额拆分","税额人民币=平台代收税额人民币+商家申报税额人民币","勾稽差0.00"],
 ["组合实收","逐行加权税后实收合计=区域组合税后实收合计","勾稽差0.00"]],[18,66,34])
wb.save(os.path.join(ATT,"附件05_偏离率毛利判定与统计口径.xlsx"))

# ---------- deliverable ----------
SNAP = "口径说明与源数据快照"
SNAP_RULE = f"'{SNAP}'!$A$5:$R$10"
SNAP_SKU = f"'{SNAP}'!$A$14:$G$25"
SNAP_PRICE = f"'{SNAP}'!$A$29:$H$100"
LS = "'模拟价盘逐行测算'"
RG = "'区域组合税差判定'"
SK = "'SKU一致性复核'"
OV = "'试价核对总览'"
LINE_END = 3 + len(LINES)
COMBO_END = 3 + len(COMBOS)
SKU_END = 3 + len(SKU_REVIEW)
wb=openpyxl.Workbook(); ws=wb.active; ws.title="试价核对总览"
ws.cell(1,1,f"{ENTITY} · 新兴市场试价税差专项报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"价盘冻结日",PRICE_FREEZE,"yyyy-mm-dd"),
 (5,"一致上限（绝对偏离率）",float(DEV_OK),PCT6),(6,"轻度偏离上限",float(DEV_LIGHT),PCT6),
 (7,"显著偏离上限",float(DEV_SIGNIFICANT),PCT6),(8,"目标毛利率容差",float(MARGIN_TOL),PCT6),
 (9,"SKU毛利一致离散度上限",float(SPREAD_OK),PCT6),(10,"SKU需复核离散度上限",float(SPREAD_WARN),PCT6),
 (11,"价盘明细行数",72,INT),(12,"区域组合行数",36,INT),(13,"SKU复核行数",12,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
overview_rows=[
 ("试价SKU数",(f"=COUNTA({SK}!A4:A{SKU_END})",12),"12个试价SKU"),
 ("市场数",(f"=COUNTA('{SNAP}'!B5:B10)/2",3),"3个新兴市场，每市场2渠道"),
 ("价盘明细行数",(f"=COUNTA({LS}!A4:A{LINE_END})",72),"12×3×2"),
 ("区域组合行数",(f"=COUNTA({RG}!A4:A{COMBO_END})",36),"12×3"),
 ("偏离-一致",(f'=COUNTIF({RG}!N4:N{COMBO_END},"一致")',BAND_CNT["一致"]),"绝对偏离率≤3%"),
 ("偏离-轻度偏离",(f'=COUNTIF({RG}!N4:N{COMBO_END},"轻度偏离")',BAND_CNT["轻度偏离"]),"3%-8%"),
 ("偏离-显著偏离",(f'=COUNTIF({RG}!N4:N{COMBO_END},"显著偏离")',BAND_CNT["显著偏离"]),"8%-15%"),
 ("偏离-严重偏离",(f'=COUNTIF({RG}!N4:N{COMBO_END},"严重偏离")',BAND_CNT["严重偏离"]),">15%"),
 ("毛利一致-SKU",(f'=COUNTIF({SK}!S4:S{SKU_END},"一致")',CONSIST_CNT["一致"]),"离散度≤5pp"),
 ("毛利需复核-SKU",(f'=COUNTIF({SK}!S4:S{SKU_END},"需复核")',CONSIST_CNT["需复核"]),"5-10pp"),
 ("毛利失衡-SKU",(f'=COUNTIF({SK}!S4:S{SKU_END},"失衡")',CONSIST_CNT["失衡"]),">10pp"),
 ("P1立即调价",(f'=COUNTIF({SK}!W4:W{SKU_END},"P1立即调价")',PRIORITY_CNT["P1立即调价"]),"SKU优先级"),
 ("P2复核调价",(f'=COUNTIF({SK}!W4:W{SKU_END},"P2复核调价")',PRIORITY_CNT["P2复核调价"]),"SKU优先级"),
 ("P3保留试价",(f'=COUNTIF({SK}!W4:W{SKU_END},"P3保留试价")',PRIORITY_CNT["P3保留试价"]),"SKU优先级"),
 ("组合税后实收合计",(f"=SUM({RG}!J4:J{COMBO_END})",float(COMP_NET_TOTAL)),"人民币，按渠道权重"),
 ("税额合计",(f"=SUM({LS}!T4:T{LINE_END})",float(TAX_CNY_TOTAL)),"人民币"),
 ("平台代收税额合计",(f"=SUM({LS}!U4:U{LINE_END})",float(PLATFORM_TAX_TOTAL)),"人民币"),
 ("商家申报税额合计",(f"=SUM({LS}!V4:V{LINE_END})",float(MERCHANT_TAX_TOTAL)),"人民币"),
 ("最大绝对偏离率",(f"=MAX({RG}!M4:M{COMBO_END})",float(max(c["abs_dev"] for c in COMBOS))),"SKU×市场格"),
 ("最低组合毛利率",(f"=MIN({RG}!P4:P{COMBO_END})",float(min(c["margin"] for c in COMBOS))),"SKU×市场格"),
]
for i,(label,formula_tuple,note) in enumerate(overview_rows,16):
    put(ws,i,1,label)
    fmt = PCT6 if label in ("最大绝对偏离率","最低组合毛利率") else NUM2 if "合计" in label else INT
    put(ws,i,2,formula_tuple,fmt=fmt)
    put(ws,i,3,note)
autowidth(ws,[26,20,58]); wrap_all(ws,1); ws.freeze_panes="A15"

# 模拟价盘逐行测算（72行）
ws=wb.create_sheet("模拟价盘逐行测算")
lh=["价盘键","SKU","SKU名称","类目","市场","渠道","币种","税种","税率","标价口径","平台代收","汇率CNY",
    "试价标价","运费附加费","税前商品净销售","税前运费净额","税额","平台代收税额","商家申报税额",
    "税额人民币","平台代收人民币","商家申报人民币","平台佣金率","平台佣金","支付费率","支付手续费",
    "商家物流成本","税后实收本地","税后实收人民币","成本人民币","行毛利率","渠道权重","加权税后实收人民币","加权试价本地"]
ws.cell(1,1,f"{ENTITY} · 模拟价盘逐行税后实收测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for idx,l in enumerate(LINES):
    row=4+idx
    vals=[l["key"],l["sku"],
      (f'=VLOOKUP($B{row},{SNAP_SKU},2,FALSE)',l["name"]),
      (f'=VLOOKUP($B{row},{SNAP_SKU},3,FALSE)',l["category"]),l["market"],l["channel"],
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},4,FALSE)',l["currency"]),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},5,FALSE)',l["tax_type"]),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},6,FALSE)',float(l["tax_rate"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},7,FALSE)',l["basis"]),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},8,FALSE)',l["collect"]),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},9,FALSE)',float(l["fx"])),
      (f'=VLOOKUP($A{row},{SNAP_PRICE},5,FALSE)',f2(l["price"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},12,FALSE)',f2(l["ship"])),
      (f'=IF(J{row}="含税",ROUND(M{row}/(1+I{row}),2),ROUND(M{row},2))',f2(l["net_merch"])),
      (f'=IF(J{row}="含税",ROUND(N{row}/(1+I{row}),2),ROUND(N{row},2))',f2(l["net_ship"])),
      (f'=IF(J{row}="含税",ROUND(M{row}+N{row}-O{row}-P{row},2),ROUND((M{row}+N{row})*I{row},2))',f2(l["tax_local"])),
      (f'=IF(K{row}="是",Q{row},0)',f2(l["platform_tax"])),
      (f'=ROUND(Q{row}-R{row},2)',f2(l["merchant_tax"])),
      (f'=ROUND(Q{row}*L{row},2)',f2(l["tax_cny"])),
      (f'=ROUND(R{row}*L{row},2)',f2(l["platform_tax_cny"])),
      (f'=ROUND(T{row}-U{row},2)',f2(l["merchant_tax_cny"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},10,FALSE)',float(l["commission_rate"])),
      (f'=ROUND(O{row}*W{row},2)',f2(l["commission"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},11,FALSE)',float(l["payment_rate"])),
      (f'=ROUND(Y{row}*IF(J{row}="含税",M{row}+N{row},(M{row}+N{row})*(1+I{row})),2)',f2(l["payment"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},13,FALSE)',f2(l["logistic"])),
      (f'=ROUND(O{row}+P{row}-X{row}-Z{row}-AA{row},2)',f2(l["net_local"])),
      (f'=ROUND(AB{row}*L{row},2)',f2(l["net_cny"])),
      (f'=VLOOKUP($B{row},{SNAP_SKU},4,FALSE)',f2(l["cost"])),
      (f'=(AC{row}-AD{row})/MAX(AC{row},1)',float(l["margin"])),
      (f'=VLOOKUP(VLOOKUP($A{row},{SNAP_PRICE},8,FALSE),{SNAP_RULE},14,FALSE)',float(l["weight"])),
      (f'=ROUND(AC{row}*AF{row},2)',f2(l["weighted_net"])),
      (f'=ROUND(M{row}*AF{row},2)',f2(l["weighted_price"]))]
    fmts={9:PCT6,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,
          23:PCT6,24:NUM2,25:PCT6,26:NUM2,27:NUM2,28:NUM2,29:NUM2,30:NUM2,31:PCT6,32:PCT6,33:NUM2,34:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[30,12,28,14,12,12,8,10,10,10,10,10,12,12,14,14,12,12,12,12,12,12,12,12,10,12,12,14,14,12,12,10,16,14])
wrap_all(ws,1); ws.freeze_panes="A4"

# 区域组合税差判定（36行）
ws=wb.create_sheet("区域组合税差判定")
ch=["组合键","SKU","SKU名称","类目","市场","币种","汇率CNY","税率","标价口径","组合税后实收人民币","三区基准人民币",
    "偏离率","绝对偏离率","偏离档位","成本人民币","组合毛利率","目标毛利率","最低毛利率","毛利率差","毛利状态",
    "加权价格系数","加权固定项","目标税后实收人民币","目标税后实收本地","建议零售价本地","现行加权试价本地","调价幅度","定价动作"]
ws.cell(1,1,f"{ENTITY} · SKU×市场跨区域税差逐项判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for idx,c in enumerate(COMBOS):
    row=4+idx; gstart=4+3*c["sku_index"]; gend=gstart+2; line_row=4+2*idx
    vals=[c["key"],c["sku"],
      (f'=VLOOKUP($B{row},{SNAP_SKU},2,FALSE)',c["name"]),
      (f'=VLOOKUP($B{row},{SNAP_SKU},3,FALSE)',c["category"]),c["market"],
      (f'={LS}!G{line_row}',c["currency"]),(f'={LS}!L{line_row}',float(c["fx"])),
      (f'={LS}!I{line_row}',float(c["tax_rate"])),(f'={LS}!J{line_row}',c["basis"]),
      (f'=ROUND(SUMIFS({LS}!$AG$4:$AG${LINE_END},{LS}!$B$4:$B${LINE_END},$B{row},{LS}!$E$4:$E${LINE_END},$E{row}),2)',f2(c["comp_net"])),
      (f'=AVERAGE(J{gstart}:J{gend})',float(c["bench"])),
      (f'=(J{row}-K{row})/MAX(K{row},1)',float(c["dev"])),
      (f'=ABS(L{row})',float(c["abs_dev"])),
      (f'=IF(M{row}<={OV}!$B$5,"一致",IF(M{row}<={OV}!$B$6,"轻度偏离",IF(M{row}<={OV}!$B$7,"显著偏离","严重偏离")))',c["band"]),
      (f'=VLOOKUP($B{row},{SNAP_SKU},4,FALSE)',f2(c["cost"])),
      (f'=(J{row}-O{row})/MAX(J{row},1)',float(c["margin"])),
      (f'=VLOOKUP($B{row},{SNAP_SKU},5,FALSE)',float(c["target"])),
      (f'=VLOOKUP($B{row},{SNAP_SKU},6,FALSE)',float(c["min_margin"])),
      (f'=P{row}-Q{row}',float(c["margin_gap"])),
      (f'=IF(P{row}<R{row},"毛利失守",IF(P{row}<Q{row}-{OV}!$B$8,"低于目标",IF(P{row}>Q{row}+{OV}!$B$8,"高于目标","目标一致")))',c["margin_status"]),
      (f"=SUMIFS('{SNAP}'!$Q$5:$Q$10,'{SNAP}'!$B$5:$B$10,$E{row})",float(c["coef"])),
      (f"=SUMIFS('{SNAP}'!$R$5:$R$10,'{SNAP}'!$B$5:$B$10,$E{row})",float(c["fixed"])),
      (f'=ROUND(O{row}/(1-Q{row}),2)',f2(c["target_net"])),
      (f'=ROUND(W{row}/G{row},2)',f2(c["target_local"])),
      (f'=ROUND((X{row}-V{row})/U{row},2)',f2(c["suggested"])),
      (f'=ROUND(SUMIFS({LS}!$AH$4:$AH${LINE_END},{LS}!$B$4:$B${LINE_END},$B{row},{LS}!$E$4:$E${LINE_END},$E{row}),2)',f2(c["current_price"])),
      (f'=(Y{row}-Z{row})/MAX(Z{row},1)',float(c["adjust"])),
      (f'=IF(N{row}="严重偏离","立即重定价",IF(N{row}="显著偏离","复核后调价",IF(T{row}="毛利失守","先保毛利","保留试价")))',c["action"])]
    fmts={7:NUM2,8:PCT6,10:NUM2,11:NUM2,12:PCT6,13:PCT6,15:NUM2,16:PCT6,17:PCT6,18:PCT6,19:PCT6,
          21:INTG,22:INTG,23:NUM2,24:NUM2,25:NUM2,26:NUM2,27:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[26,12,28,14,12,8,10,10,10,16,16,12,12,12,12,12,12,12,12,12,14,14,16,16,14,16,12,14])
wrap_all(ws,1); ws.freeze_panes="A4"

# SKU一致性复核（12行）
ws=wb.create_sheet("SKU一致性复核")
sh=["SKU","SKU名称","类目","加拿大税后实收","新加坡税后实收","阿联酋税后实收","最高税后实收","最低税后实收","实收差额",
    "加拿大偏离率","新加坡偏离率","阿联酋偏离率","最大绝对偏离率","最重偏离档位","加拿大毛利率","新加坡毛利率","阿联酋毛利率",
    "毛利率离散度","毛利一致性","严重偏离格数","显著偏离格数","毛利失守格数","行动优先级","复核建议"]
ws.cell(1,1,f"{ENTITY} · SKU级跨区域毛利一致性复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,r in enumerate(SKU_REVIEW):
    row=4+i; br=4+3*i
    vals=[r["sku"],(f'=VLOOKUP($A{row},{SNAP_SKU},2,FALSE)',r["name"]),(f'=VLOOKUP($A{row},{SNAP_SKU},3,FALSE)',r["category"]),
      (f'={RG}!J{br}',f2(r["rows"][0]["comp_net"])),(f'={RG}!J{br+1}',f2(r["rows"][1]["comp_net"])),(f'={RG}!J{br+2}',f2(r["rows"][2]["comp_net"])),
      (f'=MAX(D{row}:F{row})',f2(max(r["nets"]))),(f'=MIN(D{row}:F{row})',f2(min(r["nets"]))),(f'=ROUND(G{row}-H{row},2)',f2(r["net_gap"])),
      (f'={RG}!L{br}',float(r["rows"][0]["dev"])),(f'={RG}!L{br+1}',float(r["rows"][1]["dev"])),(f'={RG}!L{br+2}',float(r["rows"][2]["dev"])),
      (f'=MAX(ABS(J{row}),ABS(K{row}),ABS(L{row}))',float(r["max_abs"])),
      (f'=IF(M{row}<={OV}!$B$5,"一致",IF(M{row}<={OV}!$B$6,"轻度偏离",IF(M{row}<={OV}!$B$7,"显著偏离","严重偏离")))',r["worst"]["band"]),
      (f'={RG}!P{br}',float(r["rows"][0]["margin"])),(f'={RG}!P{br+1}',float(r["rows"][1]["margin"])),(f'={RG}!P{br+2}',float(r["rows"][2]["margin"])),
      (f'=MAX(O{row}:Q{row})-MIN(O{row}:Q{row})',float(r["margin_spread"])),
      (f'=IF(R{row}<={OV}!$B$9,"一致",IF(R{row}<={OV}!$B$10,"需复核","失衡"))',r["consistency"]),
      (f'=COUNTIFS({RG}!$B$4:$B${COMBO_END},$A{row},{RG}!$N$4:$N${COMBO_END},"严重偏离")',r["severe"]),
      (f'=COUNTIFS({RG}!$B$4:$B${COMBO_END},$A{row},{RG}!$N$4:$N${COMBO_END},"显著偏离")',r["significant"]),
      (f'=COUNTIFS({RG}!$B$4:$B${COMBO_END},$A{row},{RG}!$T$4:$T${COMBO_END},"毛利失守")',r["below_min"]),
      (f'=IF(OR(T{row}>0,R{row}>{OV}!$B$10),"P1立即调价",IF(OR(U{row}>0,R{row}>{OV}!$B$9,V{row}>0),"P2复核调价","P3保留试价"))',r["priority"]),
      r["recommendation"]]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:PCT6,11:PCT6,12:PCT6,13:PCT6,15:PCT6,16:PCT6,17:PCT6,18:PCT6,20:INT,21:INT,22:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,28,14,14,14,14,14,14,12,12,12,12,14,12,12,12,12,14,12,12,12,12,14,88])
wrap_all(ws,1); ws.freeze_panes="A4"

# 建议零售价矩阵（36行）
ws=wb.create_sheet("建议零售价矩阵")
mh=["SKU","SKU名称","市场","币种","标价口径","现行加权试价","建议零售价","调价幅度","税率","跨境平台试价","独立站试价",
    "目标毛利率","偏离档位","毛利状态","定价动作","执行备注"]
ws.cell(1,1,f"{ENTITY} · 试点市场建议零售价矩阵").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=36
for idx,c in enumerate(COMBOS):
    row=4+idx; rr=4+idx
    vals=[
      (f'={RG}!B{rr}',c["sku"]),(f'={RG}!C{rr}',c["name"]),(f'={RG}!E{rr}',c["market"]),
      (f'={RG}!F{rr}',c["currency"]),(f'={RG}!I{rr}',c["basis"]),(f'={RG}!Z{rr}',f2(c["current_price"])),
      (f'={RG}!Y{rr}',f2(c["suggested"])),(f'={RG}!AA{rr}',float(c["adjust"])),(f'={RG}!H{rr}',float(c["tax_rate"])),
      (f'=SUMIFS({LS}!$M$4:$M${LINE_END},{LS}!$B$4:$B${LINE_END},$A{row},{LS}!$E$4:$E${LINE_END},$C{row},{LS}!$F$4:$F${LINE_END},"跨境平台")',f2(c["lines"][0]["price"])),
      (f'=SUMIFS({LS}!$M$4:$M${LINE_END},{LS}!$B$4:$B${LINE_END},$A{row},{LS}!$E$4:$E${LINE_END},$C{row},{LS}!$F$4:$F${LINE_END},"独立站")',f2(c["lines"][1]["price"])),
      (f'={RG}!Q{rr}',float(c["target"])),(f'={RG}!N{rr}',c["band"]),(f'={RG}!T{rr}',c["margin_status"]),(f'={RG}!AB{rr}',c["action"]),
      ("含税货架价直接同步两渠道" if c["basis"]=="含税" else "税外货架价同步，结算页加税")]
    fmts={6:NUM2,7:NUM2,8:PCT6,9:PCT6,10:NUM2,11:NUM2,12:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,28,12,8,10,14,14,12,10,14,14,12,12,12,14,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计汇总与勾稽
ws=wb.create_sheet("统计汇总与勾稽")
ws.cell(1,1,f"{ENTITY} · 统计闭合与金额勾稽").font=TF; ws.merge_cells("A1:E1")
for j,h in enumerate(["核验项","公式结果","期望值","差异","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ADJ_UP = sum(1 for c in COMBOS if c["adjust"] > 0)
ADJ_DOWN = sum(1 for c in COMBOS if c["adjust"] < 0)
ADJ_FLAT = 36 - ADJ_UP - ADJ_DOWN
stat_items=[
 ("价盘明细行数",f"=COUNTA({LS}!A4:A{LINE_END})",72,INT,"12SKU×3市场×2渠道"),
 ("区域组合行数",f"=COUNTA({RG}!A4:A{COMBO_END})",36,INT,"12SKU×3市场"),
 ("SKU复核行数",f"=COUNTA({SK}!A4:A{SKU_END})",12,INT,"12SKU"),
 ("偏离一致格数",f'=COUNTIF({RG}!N4:N{COMBO_END},"一致")',BAND_CNT["一致"],INT,"档位计数"),
 ("偏离轻度格数",f'=COUNTIF({RG}!N4:N{COMBO_END},"轻度偏离")',BAND_CNT["轻度偏离"],INT,"档位计数"),
 ("偏离显著格数",f'=COUNTIF({RG}!N4:N{COMBO_END},"显著偏离")',BAND_CNT["显著偏离"],INT,"档位计数"),
 ("偏离严重格数",f'=COUNTIF({RG}!N4:N{COMBO_END},"严重偏离")',BAND_CNT["严重偏离"],INT,"档位计数"),
 ("偏离档位闭合",f'=COUNTIF({RG}!N4:N{COMBO_END},"一致")+COUNTIF({RG}!N4:N{COMBO_END},"轻度偏离")+COUNTIF({RG}!N4:N{COMBO_END},"显著偏离")+COUNTIF({RG}!N4:N{COMBO_END},"严重偏离")',36,INT,"四档合计=36"),
 ("毛利目标一致格数",f'=COUNTIF({RG}!T4:T{COMBO_END},"目标一致")',MARGIN_CNT["目标一致"],INT,"市场格毛利状态"),
 ("毛利低于目标格数",f'=COUNTIF({RG}!T4:T{COMBO_END},"低于目标")',MARGIN_CNT["低于目标"],INT,"市场格毛利状态"),
 ("毛利高于目标格数",f'=COUNTIF({RG}!T4:T{COMBO_END},"高于目标")',MARGIN_CNT["高于目标"],INT,"市场格毛利状态"),
 ("毛利失守格数",f'=COUNTIF({RG}!T4:T{COMBO_END},"毛利失守")',MARGIN_CNT["毛利失守"],INT,"市场格毛利状态"),
 ("毛利状态闭合",f'=COUNTIF({RG}!T4:T{COMBO_END},"目标一致")+COUNTIF({RG}!T4:T{COMBO_END},"低于目标")+COUNTIF({RG}!T4:T{COMBO_END},"高于目标")+COUNTIF({RG}!T4:T{COMBO_END},"毛利失守")',36,INT,"四态合计=36"),
 ("SKU毛利一致数",f'=COUNTIF({SK}!S4:S{SKU_END},"一致")',CONSIST_CNT["一致"],INT,"SKU级一致性"),
 ("SKU毛利需复核数",f'=COUNTIF({SK}!S4:S{SKU_END},"需复核")',CONSIST_CNT["需复核"],INT,"SKU级一致性"),
 ("SKU毛利失衡数",f'=COUNTIF({SK}!S4:S{SKU_END},"失衡")',CONSIST_CNT["失衡"],INT,"SKU级一致性"),
 ("SKU一致性闭合",f'=COUNTIF({SK}!S4:S{SKU_END},"一致")+COUNTIF({SK}!S4:S{SKU_END},"需复核")+COUNTIF({SK}!S4:S{SKU_END},"失衡")',12,INT,"三态合计=12"),
 ("P1立即调价SKU数",f'=COUNTIF({SK}!W4:W{SKU_END},"P1立即调价")',PRIORITY_CNT["P1立即调价"],INT,"行动优先级"),
 ("P2复核调价SKU数",f'=COUNTIF({SK}!W4:W{SKU_END},"P2复核调价")',PRIORITY_CNT["P2复核调价"],INT,"行动优先级"),
 ("P3保留试价SKU数",f'=COUNTIF({SK}!W4:W{SKU_END},"P3保留试价")',PRIORITY_CNT["P3保留试价"],INT,"行动优先级"),
 ("优先级闭合",f'=COUNTIF({SK}!W4:W{SKU_END},"P1立即调价")+COUNTIF({SK}!W4:W{SKU_END},"P2复核调价")+COUNTIF({SK}!W4:W{SKU_END},"P3保留试价")',12,INT,"三级合计=12"),
 ("组合税后实收合计",f"=SUM({RG}!J4:J{COMBO_END})",float(COMP_NET_TOTAL),NUM2,"人民币"),
 ("逐行加权实收合计",f"=SUM({LS}!AG4:AG{LINE_END})",float(LINE_WEIGHTED_TOTAL),NUM2,"人民币"),
 ("加权实收勾稽差",f"=ROUND(SUM({LS}!AG4:AG{LINE_END})-SUM({RG}!J4:J{COMBO_END}),2)",0.0,NUM2,"必须为0"),
 ("税额人民币合计",f"=SUM({LS}!T4:T{LINE_END})",float(TAX_CNY_TOTAL),NUM2,"本地税额折人民币"),
 ("平台代收人民币合计",f"=SUM({LS}!U4:U{LINE_END})",float(PLATFORM_TAX_TOTAL),NUM2,"平台代收路径"),
 ("商家申报人民币合计",f"=SUM({LS}!V4:V{LINE_END})",float(MERCHANT_TAX_TOTAL),NUM2,"商家申报路径"),
 ("税额拆分勾稽差",f"=ROUND(SUM({LS}!T4:T{LINE_END})-SUM({LS}!U4:U{LINE_END})-SUM({LS}!V4:V{LINE_END}),2)",0.0,NUM2,"必须为0"),
 ("加拿大渠道权重差",f"=ROUND(SUMIFS('{SNAP}'!$N$5:$N$10,'{SNAP}'!$B$5:$B$10,\"加拿大\")-1,6)",0.0,INTG,"权重合计=1"),
 ("新加坡渠道权重差",f"=ROUND(SUMIFS('{SNAP}'!$N$5:$N$10,'{SNAP}'!$B$5:$B$10,\"新加坡\")-1,6)",0.0,INTG,"权重合计=1"),
 ("阿联酋渠道权重差",f"=ROUND(SUMIFS('{SNAP}'!$N$5:$N$10,'{SNAP}'!$B$5:$B$10,\"阿联酋\")-1,6)",0.0,INTG,"权重合计=1"),
 ("建议零售价行数",f"=COUNTA({RG}!Y4:Y{COMBO_END})",36,INT,"36个SKU×市场格"),
 ("建议上调格数",f'=COUNTIF({RG}!AB4:AB{COMBO_END},"立即重定价")+COUNTIF({RG}!AB4:AB{COMBO_END},"复核后调价")',ACTION_CNT["立即重定价"]+ACTION_CNT["复核后调价"],INT,"按定价动作计数"),
 ("建议零售价上调方向",f'=COUNTIF({RG}!AA4:AA{COMBO_END},">0")',ADJ_UP,INT,"调价幅度>0"),
 ("建议零售价下调方向",f'=COUNTIF({RG}!AA4:AA{COMBO_END},"<0")',ADJ_DOWN,INT,"调价幅度<0"),
 ("建议零售价持平方向",f'=COUNTIF({RG}!AA4:AA{COMBO_END},0)',ADJ_FLAT,INT,"调价幅度=0"),
]
for i,(name,formula,expected,fmt,note) in enumerate(stat_items,4):
    put(ws,i,1,name); put(ws,i,2,(formula,expected),fmt=fmt); put(ws,i,3,expected,fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INTG); put(ws,i,5,note)
notes=[
 "勾稽要求：逐行加权税后实收合计=区域组合税后实收合计；税额人民币=平台代收+商家申报；差异必须为0。",
 "偏离率基准为同一SKU三个新兴市场组合税后实收人民币均值；税率、汇率、物流附加费和渠道权重均来自模拟规则。",
 "本专项为2027年货节前进入前试价核对，不使用成熟市场真实成交或月度结算数据。"]
for k,n in enumerate(notes,45):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=5)
autowidth(ws,[28,18,16,12,68]); wrap_all(ws,1); ws.freeze_panes="A4"

# 口径说明与源数据快照（唯一公式数据源）
ws=wb.create_sheet(SNAP)
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:R1")
ws.cell(2,1,"本表保存交付物公式唯一引用的输入快照：市场渠道规则（5-10行）、SKU成本目标（14-25行）、模拟价盘（29-100行）。").font=NF
ws.merge_cells("A2:R2")
ws.cell(3,1,"市场渠道税制规则快照").font=HF
rh=["规则键","市场","渠道","币种","税种","税率","标价口径","平台代收","汇率CNY","平台佣金率","支付费率","运费附加费","商家物流成本","渠道权重","价格系数","固定净收项","加权价格系数","加权固定项"]
for j,h in enumerate(rh,1): put(ws,4,j,h,bold=True,fill=HDR)
for r_idx,q in enumerate(RULES.values(),5):
    vals=[q["key"],q["market"],q["channel"],q["currency"],q["tax_type"],float(q["tax_rate"]),q["basis"],q["collect"],
          float(q["fx"]),float(q["commission"]),float(q["payment"]),f2(q["ship"]),f2(q["logistic"]),float(q["weight"]),
          float(q["coef"]),float(q["fixed"]),float(q["weighted_coef"]),float(q["weighted_fixed"])]
    fmts={6:PCT6,9:NUM2,10:PCT6,11:PCT6,12:NUM2,13:NUM2,14:PCT6,15:INTG,16:INTG,17:INTG,18:INTG}
    for j,v in enumerate(vals,1): put(ws,r_idx,j,v,fmt=fmts.get(j))
ws.cell(12,1,"SKU成本目标快照").font=HF
skh=["SKU","SKU名称","类目","单件成本CNY","目标毛利率","最低毛利率","人民币锚定零售价"]
for j,h in enumerate(skh,1): put(ws,13,j,h,bold=True,fill=HDR)
for r_idx,s in enumerate(SKUS,14):
    vals=[s["id"],s["name"],s["category"],f2(s["cost"]),float(s["target"]),float(s["min_margin"]),f2(s["anchor"])]
    for j,v in enumerate(vals,1): put(ws,r_idx,j,v,fmt=NUM2 if j in (4,7) else PCT6 if j in (5,6) else None)
ws.cell(27,1,"模拟价盘快照").font=HF
ph=["价盘键","SKU","市场","渠道","试价标价","试价因子","价盘说明","规则键"]
for j,h in enumerate(ph,1): put(ws,28,j,h,bold=True,fill=HDR)
for r_idx,l in enumerate(LINES,29):
    vals=[l["key"],l["sku"],l["market"],l["channel"],f2(l["price"]),float(l["test_factor"]),"2027年货节前模拟试价；非真实成交",f"{l['market']}|{l['channel']}"]
    for j,v in enumerate(vals,1): put(ws,r_idx,j,v,fmt=NUM2 if j==5 else INTG if j==6 else None)
for k,n in enumerate(["口径：税后实收本地=税前商品净销售+税前运费净额-平台佣金-支付手续费-商家物流成本。",
                      "口径：税后实收人民币=税后实收本地×汇率；组合口径按渠道权重加权。",
                      "口径：平台代收只影响税款申报路径，不增加或减少经济意义上的税后实收。",
                      "口径：本快照为模拟输入，不包含偏离率、毛利率或建议零售价结果。"],103):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=8)
autowidth(ws,[30,12,12,8,12,10,10,10,10,12,10,12,14,12,12,12,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 公式语义、缓存与附件校验 ----------
formula_semantics_max_error,formula_count = validate_formula_semantics(wb)
deliverable_path=os.path.join(DEL,"新兴市场试价税差专项报告.xlsx")
save_cached(wb,deliverable_path)
wv=openpyxl.load_workbook(deliverable_path,data_only=True,read_only=False)
readback_errors=[]
for (sheet,coord),expected in EXPECT.items():
    got=wv[sheet][coord].value
    if isinstance(expected,str):
        ok = got == expected
    else:
        ok = got is not None and abs(float(got)-float(expected)) < 1e-8
    if not ok: readback_errors.append((sheet,coord,expected,got))
assert not readback_errors,readback_errors[:8]
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_count=0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None,(fn,c_el.attrib)
                    cached_count += 1
assert cached_count == formula_count,(cached_count,formula_count)
all_attachments=sorted(os.path.join(ATT,f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(all_attachments)==5
for p in all_attachments:
    wb_check=openpyxl.load_workbook(p,data_only=False,read_only=True)
    accidental=[f"{wsx.title}!{cell.coordinate}" for wsx in wb_check.worksheets for row in wsx.iter_rows() for cell in row if cell.data_type=="f"]
    assert not accidental,f"{p} 存在意外公式单元格: {accidental[:5]}"
print(json.dumps({"formulas":formula_count,"cached":cached_count,"readback_errors":len(readback_errors),
                  "semantic_error":formula_semantics_max_error},ensure_ascii=False))

# ============================================================
# spec、TASK、docs、禁用词扫描与 stats
# ============================================================
TODAY = date.today().isoformat()
BASIS_CNT = Counter(l["basis"] for l in LINES)
COLLECT_CNT = Counter(l["collect"] for l in LINES)
severe_cases = [c for c in COMBOS if c["band"] == "严重偏离"]
significant_cases = [c for c in COMBOS if c["band"] == "显著偏离"]
lost_cases = [c for c in COMBOS if c["margin_status"] == "毛利失守"]
consistent_skus = [r["sku"] for r in SKU_REVIEW if r["consistency"] == "一致"]
p3_skus = [r["sku"] for r in SKU_REVIEW if r["priority"] == "P3保留试价"]
max_dev_case = max(COMBOS,key=lambda c: c["abs_dev"])
min_margin_case = min(COMBOS,key=lambda c: c["margin"])
ADJ_UP = sum(1 for c in COMBOS if c["adjust"] > 0)
ADJ_DOWN = sum(1 for c in COMBOS if c["adjust"] < 0)
ADJ_FLAT = 36 - ADJ_UP - ADJ_DOWN

skill_desc = "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。"
roles = "税务专员、税务经理、财务法务专员、合规专员、财务总监、税务代理对接人"
ability = "检查跨区域税务差异 ||| 税后实收统一折算 ||| 含税税外口径区分 ||| 税差偏离率判定 ||| 毛利一致性复核 ||| 建议零售价测算 [5/6]"
assert ability.count("[5/6]") == 1
attach_names = [
    "附件01_试价专项任务书与税制口径.xlsx",
    "附件02_试价SKU与成本目标台账.xlsx",
    "附件03_新兴市场模拟价盘.xlsx",
    "附件04_税制汇率物流规则表.xlsx",
    "附件05_偏离率毛利判定与统计口径.xlsx",
]
steps = [
    "锁定专项口径：以2026-12-15试价价盘冻结日为输入边界，对象仅为加拿大、新加坡、阿联酋3个拟试点市场、12个试价SKU、跨境平台与独立站2渠道；明确本任务是新市场进入前试价专项，不使用成熟市场月结成交复盘。",
    "统一折算税后实收：逐行读取72行模拟价盘，先按含税或税外标价剔除VAT/GST/销售税，再扣除平台佣金、支付手续费和商家物流成本，税后实收本地金额乘汇率统一折算人民币，并按渠道权重合成36个SKU×市场格。",
    "区分含税税外与代收路径：加拿大按税外标价、新加坡和阿联酋按含税标价处理；平台代收税额只影响税款现金流与申报路径，不改变经济意义上的税后实收；商家申报税额=税额-平台代收税额。",
    "判定税差偏离率：同一SKU三区基准=三个市场组合税后实收人民币均值，偏离率=(市场组合税后实收-三区基准)/三区基准；按≤3%、>3%-8%、>8%-15%、>15%判定一致、轻度偏离、显著偏离、严重偏离。",
    "复核毛利一致性：逐格计算组合毛利率=(税后实收-成本)/税后实收，按目标毛利率±3pp与最低毛利率判定市场格状态；按三市场毛利率离散度≤5pp、>5%-10pp、>10pp判定SKU级一致、需复核、失衡。",
    "测算建议零售价：目标税后实收=成本/(1-目标毛利率)，折回当地币种后用加权价格系数和加权固定项反解建议零售价；金额用Decimal+ROUND_HALF_UP保留2位，百分比保留6位。",
    "闭合统计与勾稽：复核72行价盘、36格区域组合、12行SKU复核、四档偏离、四态毛利、三级行动优先级；税额人民币=平台代收+商家申报，逐行加权实收=区域组合实收，勾稽差必须为0。",
]
golden = f"""《新兴市场试价税差专项报告》目标结论
（{ENTITY} · 加拿大/新加坡/阿联酋试价专项 · 价盘冻结日2026-12-15）

一、总体结论
本次专项覆盖12个试价SKU、3个拟试点市场、2个销售渠道，共72行模拟价盘和36个SKU×市场组合格。组合税后实收人民币合计{fmt_money(COMP_NET_TOTAL)}元，逐行加权税后实收合计同为{fmt_money(LINE_WEIGHTED_TOTAL)}元，勾稽差0.00元。偏离档位分布为一致{BAND_CNT['一致']}格、轻度偏离{BAND_CNT['轻度偏离']}格、显著偏离{BAND_CNT['显著偏离']}格、严重偏离{BAND_CNT['严重偏离']}格，合计36格。严重偏离为{'、'.join(c['key'] for c in severe_cases)}。

二、税后实收统一折算
72行价盘全部完成统一折算：先按含税/税外口径剔除间接税，再扣除平台佣金、支付手续费和商家物流成本，最后按汇率折算人民币并按渠道权重加权。税额人民币合计{fmt_money(TAX_CNY_TOTAL)}元，其中平台代收{fmt_money(PLATFORM_TAX_TOTAL)}元、商家申报{fmt_money(MERCHANT_TAX_TOTAL)}元，拆分勾稽差0.00元。平台代收只改变税款现金流路径，不增加经济意义上的税后实收。

三、含税税外口径区分
加拿大市场24行均为税外标价，新加坡与阿联酋市场48行均为含税标价。跨境平台36行平台代收标记为是，独立站36行为否。含税口径按标价和运费除以(1+税率)剔税，税外口径按标价和运费乘税率计税，两条路径不得混用。

四、税差偏离率判定
三区基准取同一SKU三个市场组合税后实收人民币均值。最大绝对偏离率为{max_dev_case['key']}的{pct6(max_dev_case['abs_dev'])}，属于严重偏离；另一个严重偏离格为{severe_cases[0]['key'] if severe_cases and severe_cases[0] != max_dev_case else severe_cases[-1]['key']}。显著偏离{BAND_CNT['显著偏离']}格主要集中在新加坡低价试价点和阿联酋主动溢价测试点。档位计数闭合为{BAND_CNT['一致']}+{BAND_CNT['轻度偏离']}+{BAND_CNT['显著偏离']}+{BAND_CNT['严重偏离']}=36。

五、毛利一致性复核
市场格毛利状态为高于目标{MARGIN_CNT['高于目标']}格、目标一致{MARGIN_CNT['目标一致']}格、低于目标{MARGIN_CNT['低于目标']}格、毛利失守{MARGIN_CNT['毛利失守']}格，合计36格。最低组合毛利率为{min_margin_case['key']}的{pct6(min_margin_case['margin'])}，低于其最低毛利率{pct6(min_margin_case['min_margin'])}，构成毛利失守。SKU级一致性为一致{CONSIST_CNT['一致']}个、需复核{CONSIST_CNT['需复核']}个、失衡{CONSIST_CNT['失衡']}个；一致SKU为{'、'.join(consistent_skus)}。

六、建议零售价测算
36个SKU×市场格均输出建议零售价。调价方向为上调{ADJ_UP}格、下调{ADJ_DOWN}格、持平{ADJ_FLAT}格。建议价不是简单拉平三区价格，而是在目标毛利率、税制口径、汇率、平台佣金、支付费率、物流附加费和渠道权重下反解。SKU-12新加坡建议零售价{fmt_money([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['suggested'])} SGD，较现行加权试价上调{pct6([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['adjust'])}；SKU-05新加坡虽严重负向偏离，但因毛利率已贴近目标，建议价持平，治理重点应放在高价区回调和投放冻结。

七、行动优先级与闭合
SKU行动优先级为P1立即调价{PRIORITY_CNT['P1立即调价']}个、P2复核调价{PRIORITY_CNT['P2复核调价']}个、P3保留试价{PRIORITY_CNT['P3保留试价']}个，P3为{'、'.join(p3_skus)}。全部计数闭合，金额勾稽差为0.00元；交付物公式{formula_count}个、OOXML缓存{cached_count}个、缓存回读零误差。"""

rubrics = [
 ["税后实收统一折算正确", f"72行模拟价盘均须完成本地税后实收与人民币折算；逐行加权合计{fmt_money(LINE_WEIGHTED_TOTAL)}元必须等于36格区域组合合计{fmt_money(COMP_NET_TOTAL)}元，勾稽差0.00元", "税后实收是跨币种、跨税制的唯一可比口径，必须先剔税再扣渠道费用并折人民币", "附件01税后实收口径、附件03模拟价盘、附件04汇率物流规则、交付物模拟价盘逐行测算/区域组合税差判定", "72行、36格容差±0；加权实收总额容差±0.01元；勾稽差=0.00", "允许调整列顺序，但含税剔税、费用扣除、汇率折算和渠道权重合成必须逐项可追溯", "直接用消费者含税支付额比较、漏扣物流成本或支付手续费、用原币横向汇总——税后实收折算失败"],
 ["含税税外口径区分正确", f"加拿大24行须按税外标价处理，新加坡和阿联酋48行须按含税标价处理；平台代收36行、商家申报36行；税额人民币{fmt_money(TAX_CNY_TOTAL)}元=平台代收{fmt_money(PLATFORM_TAX_TOTAL)}元+商家申报{fmt_money(MERCHANT_TAX_TOTAL)}元", "含税与税外混用会把税额误作收入；平台代收只改变申报路径，不改变经济税后实收", "附件01税后实收口径、附件04市场渠道税制、交付物模拟价盘逐行测算税额列", "含税48行、税外24行、平台代收36行、商家申报36行，容差±0；税额拆分差0.00元", "允许先算税额再拆分代收/申报，但含税与税外公式不得混用", "把加拿大税外价当含税价剔税，或把平台代收额再加回商家实收——口径区分失败"],
 ["税差偏离率判定正确", f"36格偏离率与四档计数必须正确：一致{BAND_CNT['一致']}格、轻度偏离{BAND_CNT['轻度偏离']}格、显著偏离{BAND_CNT['显著偏离']}格、严重偏离{BAND_CNT['严重偏离']}格；严重偏离为{'、'.join(c['key'] for c in severe_cases)}", "偏离率以同一SKU三区税后实收均值为基准，边界为3%/8%/15%；档位决定复核与投放动作", "附件05偏离率判定矩阵、交付物区域组合税差判定/SKU一致性复核", "四档合计36，容差±0；偏离率容差±0.000001；最大绝对偏离率{pct6(max_dev_case['abs_dev'])}", "允许用表格或矩阵展示，但每格必须有基准、偏离率、绝对偏离率和档位", "用成熟市场均价或单一市场作基准、漏算绝对值、四档合计不等于36——偏离率判定失败"],
 ["毛利一致性复核正确", f"市场格毛利状态必须为高于目标{MARGIN_CNT['高于目标']}格、目标一致{MARGIN_CNT['目标一致']}格、低于目标{MARGIN_CNT['低于目标']}格、毛利失守{MARGIN_CNT['毛利失守']}格；SKU级一致{CONSIST_CNT['一致']}个、需复核{CONSIST_CNT['需复核']}个、失衡{CONSIST_CNT['失衡']}个", "毛利复核同时看市场格相对目标与SKU内三市场离散度，避免只看税差忽视盈利质量", "附件02成本目标、附件05毛利复核矩阵、交付物SKU一致性复核", "市场格四态合计36、SKU级三态合计12，容差±0；毛利率与离散度容差±0.000001", "允许增加毛利桥分析，但目标容差±3pp、最低毛利率与5pp/10pp离散度规则不得改变", "只计算单市场毛利率不比较三市场离散度，或漏掉SKU-12新加坡毛利失守——毛利复核失败"],
 ["建议零售价测算正确", f"36格均须输出建议零售价；调价方向为上调{ADJ_UP}格、下调{ADJ_DOWN}格、持平{ADJ_FLAT}格；SKU-12新加坡建议价{fmt_money([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['suggested'])} SGD、上调{pct6([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['adjust'])}", "建议价必须由目标税后实收、汇率、加权价格系数和加权固定项反解，不得凭偏离方向手工调价", "附件04定价系数推导、附件05建议零售价规则、交付物区域组合税差判定/建议零售价矩阵", "36格容差±0；建议价金额容差±0.01；调价幅度容差±0.000001", "允许补充心理价位取整建议，但必须同时保留未取整的口径复算值", "直接按偏离率同比例调价、忽略固定物流成本或渠道权重——建议零售价测算失败"],
 ["新兴市场试价专项边界正确", "答案必须明确本题是2027年货节前加拿大、新加坡、阿联酋进入前试价专项，对象为12个试价SKU×2渠道模拟价盘；不得写成美国/英国/德国/澳大利亚成熟市场月度税差复盘", "T3与T2共享能力meta但场景区隔是评分核心：T3无真实成交样本，使用内置模拟税制规则和试价因子", "附件01专项任务书与排除边界、TASK.md场景、交付物口径说明与源数据快照", "3个新兴市场、2个渠道、12个SKU、72行价盘，容差±0", "允许说明试价结果后续可接入真实订单复核，但不得把模拟价盘当作成熟市场成交", "出现成熟市场月度结算、真实退款税额或美国/英国/德国/澳大利亚样本——场景区隔失败"],
 ["数据勾稽与统计闭合正确", "全部计数与金额必须闭合：72=12×3×2；36=12×3；12个SKU复核；偏离四档合计36；毛利状态四态合计36；SKU一致性三态合计12；行动优先级合计12；逐行加权实收=区域组合实收；税额=平台代收+商家申报；金额勾稽差0.00元", "闭合关系是税务专项可审计性的底线，任何合计断裂都会导致结论不可复算", "附件05统计闭合口径、交付物统计汇总与勾稽", "全部计数容差±0；金额勾稽差=0.00元；渠道权重差=0.000000", "允许增加校验项，但不得用截图或文字断言替代公式闭合", "只核对总价不核对计数，或税额拆分、渠道权重、加权实收任一勾稽差非0——统计闭合失败"],
 ["交付物公式与证据链完整", f"交付物必须含7个工作表且关键结果由真实公式联动；公式{formula_count}个、OOXML缓存{cached_count}个、缓存回读零误差；源数据快照必须保留市场渠道规则、SKU成本目标和72行价盘", "税务复核必须能回到输入快照逐层复算，硬编码结果或无缓存公式都不满足可审计要求", "deliverables/新兴市场试价税差专项报告.xlsx、口径说明与源数据快照、统计汇总与勾稽", "7表齐全容差±0；公式与缓存数量一致；缓存回读误差0", "允许工作表命名微调，但总览、逐行、区域、SKU、建议价、统计、快照七类功能不得缺", "附件直接泄漏结果、交付物全为硬编码、公式无OOXML缓存或缺源数据快照——证据链失败"],
 ["金额与比率精度正确", "金额必须使用Decimal+ROUND_HALF_UP保留2位；税率、偏离率、毛利率、离散度、调价幅度、渠道权重保留6位小数；不得出现浮点尾差、币种混加或百分比格式错误", "跨币种税务核对对精度敏感，金额2dp与比率6dp是本题统一口径", "附件01税后实收口径、附件05建议零售价规则、交付物各数值列", "金额容差±0.01元；比率容差±0.000001；金额勾稽差0.00元", "允许显示千分位或百分号样式，但底层舍入规则与精度必须一致", "金额多位小数、比率不足6位、不同币种原币直接相加——精度失败"],
 ["试价治理洞察与投放建议（加分项）", f"至少提出1条数据驱动治理建议，如：SKU-12新加坡严重负向偏离{pct6([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['dev'])}且毛利率{pct6([c for c in COMBOS if c['key']=='SKU-12|新加坡'][0]['margin'])}失守，应暂停放量并先调价；SKU-02/SKU-07毛利一致可作为首批试点组合；高价区市场需评估回调而非简单拉高低价区", "加分项考察把税差、毛利和建议价转化为试点准入、投放节奏与价格治理动作的能力", "stats.json实算结果、交付物SKU一致性复核/建议零售价矩阵", "建议必须引用具体SKU、市场、偏离率、毛利率或调价幅度", "允许等价洞察，如建立试点前税差红黄线或把P1 SKU列入周度复核", "只复述总数、无数据支撑，或建议无视毛利失守直接放量——加分项不成立"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)
prompt = f"你是{ENTITY}跨境税务专员。2027年货节前，公司拟试点加拿大、新加坡、阿联酋3个新兴市场，需基于2026-12-15冻结的12个试价SKU在跨境平台与独立站的模拟价盘，完成跨区域税差核对并输出《新兴市场试价税差专项报告.xlsx》，供试点准入、价盘调整和投放节奏决策使用。本任务是新市场进入前试价专项，不是成熟市场月度税差复盘。\n\n现提供：附件01试价专项任务书与税制口径；附件02试价SKU与成本目标台账（12个SKU）；附件03新兴市场模拟价盘（12SKU×3市场×2渠道，共72行）；附件04税制汇率物流规则表（VAT/GST/销售税、含税/税外、平台代收、汇率、物流附加费、渠道权重）；附件05偏离率毛利判定与统计口径。\n\n请完成：①按内置模拟税制规则区分加拿大税外标价与新加坡/阿联酋含税标价，识别平台代收与商家申报路径；②逐行计算税前商品净销售、税前运费净额、税额、平台佣金、支付手续费、物流成本、税后实收本地与税后实收人民币，并按渠道权重合成SKU×市场组合口径；③以同一SKU三市场组合税后实收均值为基准计算偏离率，按≤3%、>3%-8%、>8%-15%、>15%判定一致/轻度偏离/显著偏离/严重偏离；④计算组合毛利率，按目标毛利率±3pp和最低毛利率判定市场格毛利状态，并按三市场毛利率离散度复核SKU级一致性；⑤用目标税后实收、汇率、加权价格系数和加权固定项反解36格建议零售价；⑥输出SKU行动优先级和试点建议；⑦完成计数、金额、渠道权重和税额拆分勾稽。\n\n注意：金额用Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数；COUNTIFS/SUMIFS判据显式；不得使用成熟市场真实成交或月结复盘数据；平台能力选项数量/顺序以领取时为准。"
spec = {
    "tid": TID,
    "s2": "零售税务管理工作流",
    "s3": "检查跨区域税务差异",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": skill_desc,
    "roles": roles,
    "ability": ability,
    "qualification": "8年零售跨境税务、间接税测算与多市场价格治理经验，主导过新兴市场进入前VAT/GST/销售税模拟、含税税外口径区分、平台代收与自查申报拆分、跨区域税后实收折算、毛利一致性复核和建议零售价反解；熟悉用可审计Excel公式把模拟税制规则、汇率、物流附加费、渠道权重和试价因子转化为试点准入决策证据。",
    "prompt": prompt,
    "attach_list": "；".join(attach_names) + "（5份）",
    "long_attach1": "本题需要5份附件，因为新兴市场试价税差专项不是单表税率比较。附件01固定专项边界、税后实收公式、平台代收口径与排除项；附件02提供12个SKU的成本、目标毛利率、最低毛利率和主动试价因子；附件03提供72行模拟价盘和渠道权重输入；附件04提供3市场×2渠道的税率、标价口径、平台代收、汇率、佣金、支付费率、物流附加费与定价系数；附件05提供偏离率、毛利一致性、建议零售价和统计闭合规则。缺任一附件，税后实收、偏离率、毛利状态、建议零售价或勾稽关系均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "新兴市场试价税差专项报告.xlsx（deliverables/，7个工作表：试价核对总览/模拟价盘逐行测算/区域组合税差判定/SKU一致性复核/建议零售价矩阵/统计汇总与勾稽/口径说明与源数据快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含7张工作表：试价核对总览集中阈值参数和核心分布；模拟价盘逐行测算保留72行税后实收、税额拆分、费用扣除和人民币折算；区域组合税差判定保留36格基准、偏离率、档位、毛利状态和建议零售价；SKU一致性复核输出12个SKU的离散度、优先级和建议；建议零售价矩阵面向执行展示两渠道价格；统计汇总与勾稽闭合计数、金额、渠道权重和税额拆分；口径说明与源数据快照保存全部公式引用的输入。该底稿是试点准入、价盘调整和投放节奏决策的执行依据，压缩会丢失税务复核证据链。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "跨境税务专员",
}
assert "ability_options" not in spec and "ability_pick" not in spec
json.dump(spec, open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)

ability_table = ability.replace("|","\\|")
task_md = f"""---
title: 检查跨区域税务差异 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 检查跨区域税务差异 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售税务管理工作流 |
| 三级Skill | 检查跨区域税务差异 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_table} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 2027年货节前新兴市场试价税差专项。对象为加拿大、新加坡、阿联酋3个拟试点市场，12个试价SKU在跨境平台与独立站的72行模拟价盘。任务链路为税后实收统一折算→含税税外口径区分→税差偏离率判定→毛利一致性复核→建议零售价测算。

## 与同波 T2 区隔

- 本题是**新兴市场进入前试价专项**，使用模拟税制规则、模拟价盘、汇率、物流附加费和渠道权重。
- T2 是成熟跨境市场月度税差核对，使用成熟市场真实成交样本、平台代收税额、退款税额和结算实收。
- 本题不使用美国、英国、德国、澳大利亚成熟市场样本，不核对真实退款或月度结算差异。
- 本题输出试点市场建议零售价，用于2027年货节前试点准入和价格治理。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组二契约；`ability` 为6项但保留异常后缀，spec.json 不写 ability_options/ability_pick。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 核对。

## 关键数字（tmp/stats.json 实算）

- 价盘：12SKU×3市场×2渠道=72行；区域组合36格；SKU复核12行。
- 税后实收：组合合计{fmt_money(COMP_NET_TOTAL)}元；逐行加权合计{fmt_money(LINE_WEIGHTED_TOTAL)}元；勾稽差0.00元。
- 税额：人民币合计{fmt_money(TAX_CNY_TOTAL)}元=平台代收{fmt_money(PLATFORM_TAX_TOTAL)}元+商家申报{fmt_money(MERCHANT_TAX_TOTAL)}元。
- 偏离：一致{BAND_CNT['一致']}、轻度{BAND_CNT['轻度偏离']}、显著{BAND_CNT['显著偏离']}、严重{BAND_CNT['严重偏离']}；严重格为{'、'.join(c['key'] for c in severe_cases)}。
- 毛利：高于目标{MARGIN_CNT['高于目标']}、目标一致{MARGIN_CNT['目标一致']}、低于目标{MARGIN_CNT['低于目标']}、毛利失守{MARGIN_CNT['毛利失守']}；SKU一致性一致{CONSIST_CNT['一致']}、需复核{CONSIST_CNT['需复核']}、失衡{CONSIST_CNT['失衡']}。
- 建议价：36格齐全；上调{ADJ_UP}、下调{ADJ_DOWN}、持平{ADJ_FLAT}；行动优先级P1 {PRIORITY_CNT['P1立即调价']}、P2 {PRIORITY_CNT['P2复核调价']}、P3 {PRIORITY_CNT['P3保留试价']}。
- 交付物：7个工作表，公式{formula_count}个，OOXML缓存{cached_count}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{'、'.join(attach_names)}
- `deliverables/`（1）：新兴市场试价税差专项报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md = f"""---
title: 检查跨区域税务差异 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 检查跨区域税务差异

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售税务管理工作流 |
| 三级Skill | 检查跨区域税务差异 |
| 场景 | 新兴市场试价税差专项：加拿大/新加坡/阿联酋、12SKU×2渠道、进入前模拟价盘 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：检查跨区域税务差异、税后实收统一折算、含税税外口径区分、税差偏离率判定、毛利一致性复核、建议零售价测算。
- ability 为 verbatim 异常形态：6项+后缀；spec.json 不写 ability_options/ability_pick。
- difficulty=high；online=false；meta_hit=true；Rubric=10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 价盘冻结日：2026-12-15；报告基准日：2026-12-20。
- 对象：12个试价SKU、加拿大/新加坡/阿联酋3个拟试点市场、跨境平台/独立站2个渠道，共72行模拟价盘。
- 税制：加拿大销售税税外标价；新加坡GST含税标价；阿联酋VAT含税标价；平台代收只影响申报路径。
- 公式：金额Decimal+ROUND_HALF_UP保留2位；百分比按0.000000%展示。
- 区隔：本题不是成熟市场月度税差核对，不使用真实成交、退款税额或结算实收样本。

## 与 T2 成熟市场月度核对 的区隔

| 维度 | 本题 T3：新兴市场试价专项 | T2：成熟市场月度核对 |
|---|---|---|
| 市场 | 加拿大、新加坡、阿联酋 | 美国、英国、德国、澳大利亚 |
| 数据性质 | 进入前模拟价盘与内置税制规则 | 成熟市场真实成交与月度结算证据 |
| SKU/渠道 | 12个试价SKU×2渠道 | 18个核心SKU×4渠道 |
| 核心输出 | 试点准入、偏离处置、建议零售价 | 月度税差核对、退款税额与结算复核 |
| 时点 | 2027年货节前 | 2026-10月结后 |

## 关键数字（stats.json实算）

- 价盘明细72行；区域组合36格；SKU复核12行。
- 偏离档位：一致{BAND_CNT['一致']}、轻度偏离{BAND_CNT['轻度偏离']}、显著偏离{BAND_CNT['显著偏离']}、严重偏离{BAND_CNT['严重偏离']}；闭合差0。
- 毛利状态：高于目标{MARGIN_CNT['高于目标']}、目标一致{MARGIN_CNT['目标一致']}、低于目标{MARGIN_CNT['低于目标']}、毛利失守{MARGIN_CNT['毛利失守']}；闭合差0。
- SKU一致性：一致{CONSIST_CNT['一致']}、需复核{CONSIST_CNT['需复核']}、失衡{CONSIST_CNT['失衡']}；行动优先级P1 {PRIORITY_CNT['P1立即调价']}、P2 {PRIORITY_CNT['P2复核调价']}、P3 {PRIORITY_CNT['P3保留试价']}。
- 税后实收：组合合计{fmt_money(COMP_NET_TOTAL)}元；逐行加权合计{fmt_money(LINE_WEIGHTED_TOTAL)}元；勾稽差0.00元。
- 税额：人民币合计{fmt_money(TAX_CNY_TOTAL)}元；平台代收{fmt_money(PLATFORM_TAX_TOTAL)}元；商家申报{fmt_money(MERCHANT_TAX_TOTAL)}元；拆分勾稽差0.00元。
- 建议零售价：36格；上调{ADJ_UP}、下调{ADJ_DOWN}、持平{ADJ_FLAT}。
- 公式：{formula_count}个；OOXML缓存：{cached_count}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{'、'.join(attach_names)}
- deliverables/：新兴市场试价税差专项报告.xlsx（7表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
doc_dir = os.path.join(ROOT,"docs","tasks")
os.makedirs(doc_dir,exist_ok=True)
doc_path = os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

# 禁用词扫描：扫描器字面量变形，避免源码自身误命中。
BANNED = ["朵"+"芽", "Do"+"oya", "do"+"oya", "乐"+"购"+"优"+"品"]
def scan_text(text,label):
    hits=[]; lower=text.lower()
    for word in BANNED:
        if word.lower() in lower: hits.append((label,word))
    return hits
def scan_file(path):
    if path.endswith(".xlsx"):
        chunks=[]
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.endswith((".xml",".rels")): chunks.append(zf.read(name).decode("utf-8","ignore"))
        return scan_text("\n".join(chunks),os.path.basename(path))
    return scan_text(open(path,encoding="utf-8",errors="ignore").read(),os.path.basename(path))
scan_paths=[]
for base,dirs,files in os.walk(PKG):
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in files: scan_paths.append(os.path.join(base,fn))
scan_paths.append(doc_path)
brand_hits=[]
for p in dict.fromkeys(scan_paths): brand_hits.extend(scan_file(p))
assert not brand_hits,brand_hits[:8]

closure_diffs = {
    "line_count": len(LINES)-72,
    "combo_count": len(COMBOS)-36,
    "sku_count": len(SKU_REVIEW)-12,
    "band_count": sum(BAND_CNT.values())-36,
    "margin_status_count": sum(MARGIN_CNT.values())-36,
    "consistency_count": sum(CONSIST_CNT.values())-12,
    "priority_count": sum(PRIORITY_CNT.values())-12,
    "weighted_net_amount": COMP_NET_TOTAL-LINE_WEIGHTED_TOTAL,
    "tax_split_amount": TAX_CNY_TOTAL-PLATFORM_TAX_TOTAL-MERCHANT_TAX_TOTAL,
}
assert all(v == 0 for v in closure_diffs.values()),closure_diffs
stats = {
    "tid": TID,
    "generated_date": TODAY,
    "entity": ENTITY,
    "company": COMPANY,
    "price_freeze_date": PRICE_FREEZE.isoformat(),
    "report_date": REPORT_DATE.isoformat(),
    "scenario": "新兴市场试价税差专项",
    "sku_count": len(SKUS),
    "market_count": len(MARKETS),
    "channel_count": len(CHANNELS),
    "line_count": len(LINES),
    "combo_count": len(COMBOS),
    "basis_counts": dict(BASIS_CNT),
    "collect_counts": dict(COLLECT_CNT),
    "band_counts": dict(BAND_CNT),
    "margin_status_counts": dict(MARGIN_CNT),
    "consistency_counts": dict(CONSIST_CNT),
    "priority_counts": dict(PRIORITY_CNT),
    "action_counts": dict(ACTION_CNT),
    "totals": {
        "combo_net_cny": float(COMP_NET_TOTAL),
        "line_weighted_net_cny": float(LINE_WEIGHTED_TOTAL),
        "tax_cny": float(TAX_CNY_TOTAL),
        "platform_collected_tax_cny": float(PLATFORM_TAX_TOTAL),
        "merchant_declared_tax_cny": float(MERCHANT_TAX_TOTAL),
    },
    "adjust_direction_counts": {"up": ADJ_UP, "down": ADJ_DOWN, "flat": ADJ_FLAT},
    "max_abs_deviation": {"key": max_dev_case["key"], "value": float(max_dev_case["abs_dev"]), "band": max_dev_case["band"]},
    "min_combo_margin": {"key": min_margin_case["key"], "value": float(min_margin_case["margin"]), "status": min_margin_case["margin_status"]},
    "severe_cases": [{"key":c["key"],"deviation":float(c["dev"]),"margin":float(c["margin"]),"current_price":float(c["current_price"]),"suggested_price":float(c["suggested"]),"adjust":float(c["adjust"])} for c in severe_cases],
    "consistent_skus": consistent_skus,
    "p3_skus": p3_skus,
    "per_combo": [{"key":c["key"],"sku":c["sku"],"market":c["market"],"net_cny":float(c["comp_net"]),"benchmark_cny":float(c["bench"]),"deviation":float(c["dev"]),"band":c["band"],"margin":float(c["margin"]),"margin_status":c["margin_status"],"target_margin":float(c["target"]),"min_margin":float(c["min_margin"]),"current_price":float(c["current_price"]),"suggested_price":float(c["suggested"]),"adjust":float(c["adjust"]),"action":c["action"]} for c in COMBOS],
    "per_sku": [{"sku":r["sku"],"consistency":r["consistency"],"margin_spread":float(r["margin_spread"]),"max_abs_deviation":float(r["max_abs"]),"severe_count":r["severe"],"significant_count":r["significant"],"below_min_count":r["below_min"],"priority":r["priority"],"recommendation":r["recommendation"]} for r in SKU_REVIEW],
    "thresholds": {"deviation_ok":float(DEV_OK),"deviation_light":float(DEV_LIGHT),"deviation_significant":float(DEV_SIGNIFICANT),"margin_tolerance":float(MARGIN_TOL),"spread_ok":float(SPREAD_OK),"spread_warn":float(SPREAD_WARN)},
    "closure_differences": {k:float(v) for k,v in closure_diffs.items()},
    "formula_count": formula_count,
    "formula_cached_count": cached_count,
    "formula_readback_errors": len(readback_errors),
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
    "attachments": attach_names,
    "deliverable": "新兴市场试价税差专项报告.xlsx",
}
json.dump(stats, open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "tid":TID,"formulas":formula_count,"cached":cached_count,"readback_errors":len(readback_errors),
    "semantic_error":formula_semantics_max_error,"bands":dict(BAND_CNT),"margin_status":dict(MARGIN_CNT),
    "consistency":dict(CONSIST_CNT),"priority":dict(PRIORITY_CNT),"closure":{k:float(v) for k,v in closure_diffs.items()},
    "brand_hits":len(brand_hits),
},ensure_ascii=False))
