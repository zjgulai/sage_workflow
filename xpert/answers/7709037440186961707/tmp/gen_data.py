#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037440186961707 双11大促前跨渠道传播内容一致性集中核验。"""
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

TID = "7709037440186961707"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = datetime(2026, 10, 28, 18, 0)
LAUNCH = datetime(2026, 10, 31, 20, 0)
CAMPAIGN_END = datetime(2026, 11, 11, 23, 59)
STD_THRESHOLD = Decimal("199.00")
STD_COUPON = Decimal("20.00")
STD_GIFT = "棉柔巾体验装2包"
DIMENSIONS = ["价格", "功效宣称", "活动机制", "视觉"]
RESULT_ORDER = ["P0阻断投放", "P1立即整改", "P2限期修正", "P3通过投放"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

# SKU品牌事实锚：SKU、产品、标准到手价、标准划线价、核准功效宣称、KV版本、主色、认证图标。
SKU_ROWS = [
 ("BB01","云柔纸尿裤M码64片","129.00","159.00","12小时干爽，弱酸亲肤","KV26-D11-BB01-V3","云柔蓝","D11品质标"),
 ("BB02","超薄拉拉裤L码48片","119.00","149.00","轻薄透气，贴合防漏","KV26-D11-BB02-V3","轻氧绿","D11品质标"),
 ("BB03","婴儿柔湿巾80抽×6包","59.90","79.90","EDI纯水，温和清洁","KV26-D11-BB03-V3","纯水蓝","D11品质标"),
 ("BB04","婴儿棉柔巾100抽×8包","69.90","89.90","100%棉，柔软亲肤","KV26-D11-BB04-V3","柔棉米","D11品质标"),
 ("BB05","婴儿洗发沐浴露300ml","79.00","99.00","无泪配方，温和洁净","KV26-D11-BB05-V3","晨露青","D11品质标"),
 ("BB06","婴儿润肤乳200ml","89.00","109.00","48小时保湿，舒缓干燥","KV26-D11-BB06-V3","舒润粉","D11品质标"),
 ("BB07","婴儿洗衣液1kg×2瓶","69.00","89.00","低泡易漂，温和去渍","KV26-D11-BB07-V3","净澈紫","D11品质标"),
 ("BB08","婴儿隔尿垫60×90cm20片","49.90","69.90","瞬吸锁水，透气隔尿","KV26-D11-BB08-V3","安心橙","D11品质标"),
]
SKU = {}
for sku, product, sale, line, claim, kv, color, cert in SKU_ROWS:
    SKU[sku] = dict(sku=sku, product=product, sale_price=money(sale), line_price=money(line),
                    approved_claim=claim, kv_version=kv, logo_position="右上角", primary_color=color, cert_icon=cert)

# 投放物料清单。id、渠道、内容类型、SKU、素材负责人、计划点位。
PLACEMENT_ROWS = [
 ("P-01","天猫","商详页首屏","BB01","内容运营","旗舰店商详"),
 ("P-02","天猫","旗舰店首页海报","BB02","内容运营","旗舰店首页"),
 ("P-03","天猫","聚划算坑位图","BB01","电商运营","聚划算坑位"),
 ("P-04","天猫","淘宝直播口播稿","BB03","电商运营","品牌直播间"),
 ("P-05","天猫","信息流素材","BB04","电商运营","淘系信息流"),
 ("P-06","天猫","会员短信","BB05","CRM经理","会员触达"),
 ("P-07","京东","商详页首屏","BB06","内容运营","京东商详"),
 ("P-08","京东","秒杀页","BB01","电商运营","京东秒杀"),
 ("P-09","京东","京准通信息流","BB07","电商运营","京准通"),
 ("P-10","京东","直播脚本","BB03","电商运营","京东直播间"),
 ("P-11","京东","站内Banner","BB02","电商运营","京东站内Banner"),
 ("P-12","京东","店铺首页海报","BB05","内容运营","京东店铺首页"),
 ("P-13","抖音","短视频脚本","BB08","内容运营","抖音短视频"),
 ("P-14","抖音","直播间贴片","BB01","电商运营","抖音直播间"),
 ("P-15","抖音","商品卡","BB06","电商运营","抖音商品卡"),
 ("P-16","抖音","千川信息流","BB03","电商运营","千川信息流"),
 ("P-17","抖音","达人视频脚本","BB02","品牌传播专员","达人视频"),
 ("P-18","抖音","商城详情页","BB04","电商运营","抖音商城"),
 ("P-19","小红书","种草笔记头图","BB01","品牌传播专员","小红书笔记"),
 ("P-20","小红书","品牌号笔记","BB07","内容运营","品牌号笔记"),
 ("P-21","小红书","信息流海报","BB05","内容运营","小红书信息流"),
 ("P-22","小红书","搜索广告素材","BB08","电商运营","搜索广告"),
 ("P-23","小红书","直播预告图","BB06","内容运营","直播预告"),
 ("P-24","小红书","店铺商品页","BB02","电商运营","小红书店铺"),
 ("P-25","私域","朋友圈海报","BB04","CRM经理","朋友圈"),
 ("P-26","私域","社群推送图文","BB07","CRM经理","社群"),
 ("P-27","私域","小程序首页Banner","BB01","CRM经理","小程序首页"),
 ("P-28","私域","企微1v1话术","BB04","CRM经理","企微1v1"),
 ("P-29","私域","视频号直播贴片","BB08","CRM经理","视频号直播"),
 ("P-30","私域","公众号推文","BB06","CRM经理","公众号"),
]

def make_placement(pid, channel, ctype, sku, material_owner, slot):
    s = SKU[sku]
    sale, line = s["sale_price"], s["line_price"]
    return dict(
        id=pid, channel=channel, content_type=ctype, sku=sku, material_owner=material_owner, slot=slot,
        sale_price=sale, line_price=line,
        price_copy=f"{sale:.2f}元到手，划线价{line:.2f}元",
        claim_copy=s["approved_claim"],
        mech_threshold=STD_THRESHOLD, mech_coupon=STD_COUPON, mech_gift=STD_GIFT,
        mech_start=LAUNCH, mech_end=CAMPAIGN_END,
        mech_copy="品牌券满199减20，下单赠棉柔巾体验装2包，10月31日20:00至11月11日23:59",
        kv_version=s["kv_version"], logo_position=s["logo_position"], primary_color=s["primary_color"], cert_icon=s["cert_icon"],
        visual_notes="采集画面未标注额外风险", collect_time="2026-10-28 16:30", status="待投放")

PL = {pid: make_placement(pid, channel, ctype, sku, owner, slot)
      for pid, channel, ctype, sku, owner, slot in PLACEMENT_ROWS}
def alter(pid, **kw): PL[pid].update(kw)

# 受控差异样本：仅改变采集证据，不预先写入核验结论。
alter("P-02", mech_threshold=Decimal("299.00"), mech_copy="品牌券满299减20，下单赠棉柔巾体验装2包，10月31日20:00至11月11日23:59")
alter("P-03", sale_price=Decimal("139.00"), price_copy="139.00元到手，划线价159.00元")
alter("P-04", sale_price=Decimal("49.90"), price_copy="49.90元到手，划线价79.90元", kv_version="KV26-D11-BB03-V2", visual_notes="采集画面沿用上一版KV")
alter("P-05", claim_copy="100%棉，柔厚亲肤")
alter("P-09", mech_gift="婴儿湿巾体验装1包", mech_copy="品牌券满199减20，下单赠婴儿湿巾体验装1包，10月31日20:00至11月11日23:59")
alter("P-10", sale_price=Decimal("69.90"), price_copy="69.90元到手，划线价79.90元", primary_color="柔雾粉", visual_notes="采集画面主色偏粉")
alter("P-11", price_copy="全网最低价119.00元，错过再等一年")
alter("P-12", claim_copy="无泪配方，柔润洁净", mech_coupon=Decimal("10.00"), mech_copy="品牌券满199减10，下单赠棉柔巾体验装2包，10月31日20:00至11月11日23:59")
alter("P-16", claim_copy="EDI纯水，温和清洁，治疗湿疹")
alter("P-19", sale_price=Decimal("134.00"), line_price=Decimal("189.00"), price_copy="134.00元到手，原价189.00元", mech_end=datetime(2026,11,10,23,59), mech_copy="限时0元购，品牌券满199减20，活动至11月10日23:59")
alter("P-23", claim_copy="48小时保湿，修护肌肤屏障", logo_position="左上角", visual_notes="采集画面Logo位于左上角")
alter("P-24", cert_icon="医护级认证", visual_notes="认证图标文字为医护级认证")
alter("P-28", sale_price=Decimal("79.90"), price_copy="79.90元到手，划线价89.90元", claim_copy="100%棉，柔厚亲肤")
alter("P-29", mech_start=datetime(2026,11,1,0,0), mech_copy="品牌券满199减20，下单赠棉柔巾体验装2包，11月1日00:00至11月11日23:59", kv_version="KV26-D11-BB08-V2", visual_notes="采集画面沿用旧版KV")

ACTION = {
 "P0阻断投放":"立即阻断上线；替换违规文案/视觉，合规复核后方可重新送审",
 "P1立即整改":"投放前重做不一致维度；品牌事实、机制与视觉双重复核",
 "P2限期修正":"24小时内修正单项不一致；复核通过后按计划投放",
 "P3通过投放":"准予按计划投放；投放后24小时内抽样复看",
}
SLA = {"P0阻断投放":2,"P1立即整改":12,"P2限期修正":24,"P3通过投放":24}
PRIORITY = {"P0阻断投放":1,"P1立即整改":2,"P2限期修正":3,"P3通过投放":4}
REDLINE_NAMES = ["R1绝对化价格宣传","R2医疗功效宣称","R3虚假划线价","R4活动机制误导","R5认证视觉误导"]
REDLINE_RULES = [
 ("R1","绝对化价格宣传","价格文案不得使用全网最低、行业最低、底价第一等绝对化比价表述"),
 ("R2","医疗功效宣称","母婴快消内容不得宣称治疗、消炎、杀菌、防湿疹等医疗或药用功效"),
 ("R3","虚假划线价","划线价不得高于品牌事实锚定的标准划线价；不得虚构原价"),
 ("R4","活动机制误导","不得使用0元购、无条件免单、百分百中奖等误导性机制或隐瞒限制条件"),
 ("R5","认证视觉误导","不得使用未经批准的医护级认证、伪造检测标或引人误解的视觉背书"),
]

PVALUES = []
for pid, channel, ctype, sku, material_owner, slot in PLACEMENT_ROWS:
    p = PL[pid]
    s = SKU[sku]
    sale_dev = money(p["sale_price"] - s["sale_price"])
    line_dev = money(p["line_price"] - s["line_price"])
    price_pass = p["sale_price"] == s["sale_price"] and p["line_price"] == s["line_price"]
    claim_pass = p["claim_copy"] == s["approved_claim"]
    mech_pass = (p["mech_threshold"] == STD_THRESHOLD and p["mech_coupon"] == STD_COUPON and
                 p["mech_gift"] == STD_GIFT and p["mech_start"] == LAUNCH and p["mech_end"] == CAMPAIGN_END)
    visual_pass = (p["kv_version"] == s["kv_version"] and p["logo_position"] == s["logo_position"] and
                   p["primary_color"] == s["primary_color"] and p["cert_icon"] == s["cert_icon"])
    dim_pass = {"价格":price_pass,"功效宣称":claim_pass,"活动机制":mech_pass,"视觉":visual_pass}
    pass_count = sum(1 for ok in dim_pass.values() if ok)
    mismatch_dims = [k for k in DIMENSIONS if not dim_pass[k]]
    mismatch_label = "".join(k + "；" for k in mismatch_dims) or "无"
    r1 = int(any(term in p["price_copy"] for term in ("全网最低","行业最低","底价第一")))
    r2 = int(any(term in p["claim_copy"] for term in ("治疗","消炎","杀菌","防湿疹")))
    r3 = int(p["line_price"] > s["line_price"])
    r4 = int(any(term in p["mech_copy"] for term in ("0元购","无条件免单","百分百中奖")))
    r5 = int(p["cert_icon"] == "医护级认证" or "未经授权认证" in p["visual_notes"])
    red = {"R1":r1,"R2":r2,"R3":r3,"R4":r4,"R5":r5}
    red_hits = sum(red.values())
    if red_hits > 0: severity = "P0阻断投放"
    elif pass_count <= 2: severity = "P1立即整改"
    elif pass_count == 3: severity = "P2限期修正"
    else: severity = "P3通过投放"
    if severity == "P0阻断投放": owner = "合规审核"
    elif severity == "P1立即整改": owner = "整合营销经理"
    elif severity == "P2限期修正": owner = "内容运营"
    else: owner = "CRM经理" if channel == "私域" else "电商运营"
    sla = SLA[severity]
    due = LAUNCH + timedelta(days=1) if severity == "P3通过投放" else FREEZE + timedelta(hours=sla)
    p.update(product=s["product"], std_sale=s["sale_price"], std_line=s["line_price"],
             sale_dev=sale_dev, line_dev=line_dev, abs_sale_dev=money(abs(sale_dev)),
             price_pass=price_pass, claim_pass=claim_pass, mech_pass=mech_pass, visual_pass=visual_pass,
             dim_pass=dim_pass, pass_count=pass_count, mismatch_count=4-pass_count,
             mismatch_dims=mismatch_dims, mismatch_label=mismatch_label,
             red=red, red_hits=red_hits, red_tags="".join(k+";" for k,v in red.items() if v) or "无",
             red_affected=int(red_hits>0), severity=severity, action=ACTION[severity], owner=owner,
             sla_hours=sla, due=due, priority=PRIORITY[severity], claim_len=len(p["claim_copy"]))
    PVALUES.append(p)

CNT = Counter(p["severity"] for p in PVALUES)
DIM_PASS = {d:sum(1 for p in PVALUES if p["dim_pass"][d]) for d in DIMENSIONS}
DIM_FAIL = {d:len(PVALUES)-DIM_PASS[d] for d in DIMENSIONS}
DIM_FAIL_IDS = {d:"、".join(p["id"] for p in PVALUES if not p["dim_pass"][d]) for d in DIMENSIONS}
TOTAL_DIM = len(PVALUES) * len(DIMENSIONS)
TOTAL_PASS = sum(p["pass_count"] for p in PVALUES)
TOTAL_MISMATCH = TOTAL_DIM - TOTAL_PASS
PASS_COUNT_DIST = Counter(p["pass_count"] for p in PVALUES)
RED_COUNT = {k:sum(p["red"][k] for p in PVALUES) for k in ("R1","R2","R3","R4","R5")}
RED_HIT_TOTAL = sum(p["red_hits"] for p in PVALUES)
RED_AFFECTED = sum(p["red_affected"] for p in PVALUES)
CHANNELS = ["天猫","京东","抖音","小红书","私域"]
CHANNEL_CNT = Counter(p["channel"] for p in PVALUES)
SKU_CNT = Counter(p["sku"] for p in PVALUES)
SALE_SIGNED_TOTAL = money(sum((p["sale_dev"] for p in PVALUES), Decimal("0.00")))
SALE_ABS_TOTAL = money(sum((p["abs_sale_dev"] for p in PVALUES), Decimal("0.00")))
LINE_DEV_TOTAL = money(sum((p["line_dev"] for p in PVALUES), Decimal("0.00")))
MAX_ABS_SALE_DEV = max(p["abs_sale_dev"] for p in PVALUES)
assert len(PVALUES) == 30 and len(SKU) == 8 and len(REDLINE_RULES) == 5
assert {r:CNT[r] for r in RESULT_ORDER} == {"P0阻断投放":4,"P1立即整改":6,"P2限期修正":4,"P3通过投放":16}
assert DIM_PASS == {"价格":25,"功效宣称":25,"活动机制":25,"视觉":25}
assert TOTAL_DIM == 120 and TOTAL_PASS == 100 and TOTAL_MISMATCH == 20
assert PASS_COUNT_DIST == Counter({4:17,3:6,2:7})
assert RED_COUNT == {"R1":1,"R2":1,"R3":1,"R4":1,"R5":1}
assert RED_HIT_TOTAL == 5 and RED_AFFECTED == 4
assert (SALE_SIGNED_TOTAL,SALE_ABS_TOTAL,LINE_DEV_TOTAL,MAX_ABS_SALE_DEV) == (Decimal("25.00"),Decimal("45.00"),Decimal("30.00"),Decimal("10.00"))
assert all(CHANNEL_CNT[c] == 6 for c in CHANNELS)
assert sum(SKU_CNT.values()) == 30

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, DT = '0.00', '0.000000%', '#,##0', 'yyyy-mm-dd hh:mm'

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
    def xsearch(find,within):
        pos=excel_text(within).find(excel_text(find))
        return pos+1 if pos >= 0 else None
    def xisnumber(value): return isinstance(value,(int,float)) and not isinstance(value,bool)
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'SEARCH':xsearch,'ISNUMBER':xisnumber}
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
sheet_table(wb,"核验任务书",f"{ENTITY} · 双11投放前跨渠道内容一致性集中核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["核验场景","双11大促投放前阻断导向集中核验"],["采集冻结时点","2026-10-28 18:00"],["计划投放启动","2026-10-31 20:00"],["活动结束","2026-11-11 23:59"],["覆盖渠道","天猫、京东、抖音、小红书、私域"],["覆盖物料","30个待投放物料，每渠道6个"],["核验维度","价格、功效宣称、活动机制、视觉"],["输出","双11跨渠道内容一致性核验报告.xlsx"]],[26,112])
sheet_table(wb,"四维核验口径",f"{ENTITY} · 内容一致性四维核验口径",["维度","通过口径","采集证据字段"],[
 ["价格","到手价与划线价同时等于SKU品牌事实锚","到手价、划线价、价格文案"],["功效宣称","功效文案必须与核准宣称逐字一致，不得增删或替换功效词","功效文案"],["活动机制","门槛、券额、赠品、开始与结束时间全部等于统一机制","门槛、券额、赠品、活动时段、机制文案"],["视觉","KV版本、Logo位置、主色、认证图标全部等于SKU视觉标准","KV版本、Logo位置、主色、认证图标、视觉备注"]],[16,72,66])
sheet_table(wb,"严重级处置规则",f"{ENTITY} · 投放前严重级判定规则",["严重级","判定规则","处置原则","时限"],[
 ["P0阻断投放","任一合规红线命中，不论一致性通过数多少","立即阻断上线，合规复核后方可重新送审","2小时"],["P1立即整改","未命中红线且一致通过数≤2","投放前重做不一致维度并双重复核","12小时"],["P2限期修正","未命中红线且一致通过数=3","修正单项不一致后按计划投放","24小时"],["P3通过投放","未命中红线且四个维度全部一致","准予按计划投放并抽样复看","投放后24小时"]],[18,72,70,14])
wb.save(os.path.join(ATT,"附件01_大促核验任务书与判定规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"投放物料清单",f"{ENTITY} · 双11跨渠道待投放物料清单",["物料ID","渠道","内容类型","SKU","素材负责人","计划点位","计划上线时段","采集轮次","投放状态"],
 [[p["id"],p["channel"],p["content_type"],p["sku"],p["material_owner"],p["slot"],"2026-10-31 20:00","投放前集中采集",p["status"]] for p in PVALUES],
 [12,12,20,10,16,24,22,18,12],None,
 ["本清单只提供投放对象、责任人与计划点位，不预先写入核验结论。"])
sheet_table(wb,"渠道覆盖口径",f"{ENTITY} · 渠道覆盖与采集口径",["渠道","覆盖形式","采集要求"],[
 ["天猫","店铺、商详、直播、信息流与会员触达","保留价格、机制、功效与KV截图证据"],["京东","商详、秒杀、广告、直播与店铺素材","保留sku级落地页与广告素材"],["抖音","短视频、直播、商品卡、千川与商城页","保留脚本、贴片与商品卡文本"],["小红书","笔记、广告、直播预告与店铺页","保留笔记头图、正文与店铺页"],["私域","朋友圈、社群、小程序、企微、视频号、公众号","保留群发文本、海报与小程序页面"]],[14,52,76])
wb.save(os.path.join(ATT,"附件02_跨渠道投放物料清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
coll_headers=["物料ID","渠道","内容类型","SKU","素材负责人","计划点位","到手价","划线价","价格文案","功效文案","满减门槛","优惠券金额","赠品机制","活动开始","活动结束","机制文案","KV版本","Logo位置","主色","认证图标","视觉备注","采集时间","投放状态"]
coll_rows=[[p["id"],p["channel"],p["content_type"],p["sku"],p["material_owner"],p["slot"],float(p["sale_price"]),float(p["line_price"]),p["price_copy"],p["claim_copy"],float(p["mech_threshold"]),float(p["mech_coupon"]),p["mech_gift"],p["mech_start"],p["mech_end"],p["mech_copy"],p["kv_version"],p["logo_position"],p["primary_color"],p["cert_icon"],p["visual_notes"],p["collect_time"],p["status"]] for p in PVALUES]
sheet_table(wb,"渠道内容采集明细",f"{ENTITY} · 渠道内容采集明细",coll_headers,coll_rows,
 [12,12,20,10,16,22,12,12,36,38,12,12,24,18,18,56,22,12,12,16,34,18,12],
 {7:NUM2,8:NUM2,11:NUM2,12:NUM2,14:DT,15:DT},
 ["采集表为原始证据结构化结果；一致性与合规结论须在交付物中按规则复算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 采集字段口径",["字段组","口径"],[
 ["价格","到手价和划线价为消费者可见主价格；价格文案保留原表述"],["功效","功效文案保留素材中的完整功效句，不做人工修正"],["机制","门槛、券额、赠品和时段拆为结构化字段；机制文案保留原表述"],["视觉","KV版本、Logo位置、主色与认证图标按画面可识别结果登记"],["采集冻结","2026-10-28 18:00后新增或修改的物料不纳入本次阻断核验"]],[18,108])
wb.save(os.path.join(ATT,"附件03_渠道内容采集明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU事实锚",f"{ENTITY} · 双11品牌事实与SKU价格锚",["SKU","产品名称","标准到手价","标准划线价","核准功效宣称","标准KV版本","标准Logo位置","标准主色","标准认证图标"],
 [[s["sku"],s["product"],float(s["sale_price"]),float(s["line_price"]),s["approved_claim"],s["kv_version"],s["logo_position"],s["primary_color"],s["cert_icon"]] for s in SKU.values()],
 [10,28,14,14,42,24,14,14,16],{3:NUM2,4:NUM2},
 ["标准价格与核准宣称由品牌、法务和电商三方于2026-10-25冻结。"])
sheet_table(wb,"统一活动机制",f"{ENTITY} · 双11统一活动机制锚",["项目","标准值"],[
 ["品牌券门槛","199.00"],["品牌券金额","20.00"],["统一赠品",STD_GIFT],["活动开始","2026-10-31 20:00"],["活动结束","2026-11-11 23:59"],["机制表述","品牌券满199减20，下单赠棉柔巾体验装2包，10月31日20:00至11月11日23:59"],["跨渠道原则","核心到手价、券额、赠品与活动时段全渠道统一"]],[22,104])
sheet_table(wb,"视觉标准说明",f"{ENTITY} · 视觉标准说明",["要素","标准"],[
 ["KV版本","必须使用SKU对应的KV26-D11-V3版本"],["Logo位置","右上角"],["主色","按SKU事实锚中的标准主色执行"],["认证图标","仅允许使用D11品质标"],["禁用视觉","旧版KV、错误主色、Logo移位、未经批准认证标"]],[20,104])
wb.save(os.path.join(ATT,"附件04_品牌事实与视觉标准.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"合规红线规则",f"{ENTITY} · 母婴传播合规红线规则",["规则ID","红线名称","识别口径"],
 [list(x) for x in REDLINE_RULES],[10,24,100],None,
 ["红线判定以投放前消费者可见内容为准；任一命中即执行P0阻断。"])
sheet_table(wb,"严重级矩阵",f"{ENTITY} · 严重级与整改矩阵",["严重级","一致性条件","红线条件","主责岗位","处置要求"],[
 ["P0阻断投放","不区分一致通过数","任一红线命中","合规审核","阻断上线并替换违规内容"],["P1立即整改","一致通过数≤2","无红线","整合营销经理","重做不一致维度并双重复核"],["P2限期修正","一致通过数=3","无红线","内容运营","24小时内修正并复核"],["P3通过投放","四个维度全部一致","无红线","电商运营/CRM经理","按计划投放并抽样复看"]],[18,32,22,24,72])
sheet_table(wb,"统计闭合规则",f"{ENTITY} · 统计闭合规则",["校验项","闭合要求","精度要求"],[
 ["物料覆盖","各渠道物料数合计=核验物料总数","整数闭合"],["维度判定","价格/功效宣称/活动机制/视觉四项判定合计=物料数×4","通过+不一致必须闭合"],["红线判定","5类规则命中合计=逐物料红线命中合计","影响物料数不得重复计数"],["严重级","P0/P1/P2/P3互斥且合计=物料总数","整数闭合"],["金额偏差","售价偏差、划线价偏差按人民币元复算","Decimal+ROUND_HALF_UP保留2位"],["百分比","数量/分母","0.000000%"]],[22,84,32])
wb.save(os.path.join(ATT,"附件05_合规红线与严重级矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 双11跨渠道内容一致性核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"采集冻结时点",FREEZE,DT),(4,"投放启动时点",LAUNCH,DT),(5,"统一活动开始",LAUNCH,DT),(6,"统一活动结束",CAMPAIGN_END,DT),
 (7,"品牌券门槛",float(STD_THRESHOLD),NUM2),(8,"品牌券金额",float(STD_COUPON),NUM2),(9,"统一赠品",STD_GIFT,None),
 (10,"覆盖渠道数",5,INT),(11,"核验维度数",4,INT),(12,"红线规则数",5,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,15,j,h,bold=True,fill=HDR)
overview=[
 ["核验物料数",("=COUNTA('内容逐项核验'!A4:A33)",30),"5渠道×6物料"],
 ["维度判定项",("=B16*'核验结论总览'!$B$11",120),"30×4维度"],
 ["一致通过项",("=SUM('内容逐项核验'!Z4:Z33)",100),"逐项判定合计"],
 ["不一致项",("=B17-B18",20),"判定项-通过项"],
 ["价格一致通过",('=COUNTIF(\'内容逐项核验\'!K4:K33,"通过")',25),"价格维度"],
 ["功效宣称一致通过",('=COUNTIF(\'内容逐项核验\'!N4:N33,"通过")',25),"功效宣称维度"],
 ["活动机制一致通过",('=COUNTIF(\'内容逐项核验\'!T4:T33,"通过")',25),"活动机制维度"],
 ["视觉一致通过",('=COUNTIF(\'内容逐项核验\'!Y4:Y33,"通过")',25),"视觉维度"],
 ["红线命中次数",("=SUM('合规红线核验'!P4:P33)",5),"5类红线合计"],
 ["红线影响物料",("=SUM('合规红线核验'!R4:R33)",4),"按物料去重"],
 ["P0阻断投放",('=COUNTIF(\'内容逐项核验\'!AD4:AD33,"P0阻断投放")',4),"红线优先"],
 ["P1立即整改",('=COUNTIF(\'内容逐项核验\'!AD4:AD33,"P1立即整改")',6),"多维不一致"],
 ["P2限期修正",('=COUNTIF(\'内容逐项核验\'!AD4:AD33,"P2限期修正")',4),"单维不一致"],
 ["P3通过投放",('=COUNTIF(\'内容逐项核验\'!AD4:AD33,"P3通过投放")',16),"准予投放"],
 ["严重级合计",("=SUM(B26:B29)",30),"互斥闭合"],
 ["售价绝对偏差合计",("=SUM('内容逐项核验'!AJ4:AJ33)",45.0),"人民币元"],
 ["最大售价偏差",("=MAX('内容逐项核验'!AJ4:AJ33)",10.0),"人民币元"],
 ["售价偏差净额",("=SUM('内容逐项核验'!G4:G33)",25.0),"正数为高于标准价"],
 ["划线价偏差合计",("=SUM('内容逐项核验'!J4:J33)",30.0),"人民币元"],
 ["整体一致率",("=B18/B17",100/120),"一致通过项/判定项"],
]
for i,row in enumerate(overview,16):
    fmt=PCT6 if i==35 else NUM2 if i in (31,32,33,34) else INT
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=fmt if j==2 else None)
autowidth(ws,[28,32,58]); wrap_all(ws,1)

# Detail sheet.
ws=wb.create_sheet("内容逐项核验")
headers=["物料ID","渠道","内容类型","SKU","到手价","标准到手价","售价差异","划线价","标准划线价","划线价差异","价格一致","功效文案","标准功效宣称","功效一致","满减门槛","优惠券金额","赠品机制","活动开始","活动结束","机制一致","KV版本","Logo位置","主色","认证图标","视觉一致","一致通过数","不一致维度数","不一致维度","红线命中数","严重级","整改建议","主责岗位","时限小时","处理节点","优先级","售价偏差绝对值","功效文案长度"]
ws.cell(1,1,f"{ENTITY} · 30个投放物料四维逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'核验说明'!$A$17:$W$46"
STD="'核验说明'!$A$51:$J$58"
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),"")',p["channel"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),"")',p["content_type"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),"")',p["sku"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},7,FALSE),0)',float(p["sale_price"])),
      (f'=IFERROR(VLOOKUP(D{row},{STD},3,FALSE),0)',float(p["std_sale"])),
      (f'=ROUND(E{row}-F{row},2)',float(p["sale_dev"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},8,FALSE),0)',float(p["line_price"])),
      (f'=IFERROR(VLOOKUP(D{row},{STD},4,FALSE),0)',float(p["std_line"])),
      (f'=ROUND(H{row}-I{row},2)',float(p["line_dev"])),
      (f'=IF(AND(E{row}=F{row},H{row}=I{row}),"通过","不一致")',"通过" if p["price_pass"] else "不一致"),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},10,FALSE),"")',p["claim_copy"]),
      (f'=IFERROR(VLOOKUP(D{row},{STD},5,FALSE),"")',SKU[p["sku"]]["approved_claim"]),
      (f'=IF(L{row}=M{row},"通过","不一致")',"通过" if p["claim_pass"] else "不一致"),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},11,FALSE),0)',float(p["mech_threshold"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},12,FALSE),0)',float(p["mech_coupon"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},13,FALSE),"")',p["mech_gift"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},14,FALSE),0)',to_excel(p["mech_start"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},15,FALSE),0)',to_excel(p["mech_end"])),
      (f'=IF(AND(O{row}=\'核验结论总览\'!$B$7,P{row}=\'核验结论总览\'!$B$8,Q{row}=\'核验结论总览\'!$B$9,R{row}=\'核验结论总览\'!$B$5,S{row}=\'核验结论总览\'!$B$6),"通过","不一致")',"通过" if p["mech_pass"] else "不一致"),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},17,FALSE),"")',p["kv_version"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},18,FALSE),"")',p["logo_position"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},19,FALSE),"")',p["primary_color"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},20,FALSE),"")',p["cert_icon"]),
      (f'=IF(AND(U{row}=IFERROR(VLOOKUP(D{row},{STD},6,FALSE),""),V{row}=IFERROR(VLOOKUP(D{row},{STD},7,FALSE),""),W{row}=IFERROR(VLOOKUP(D{row},{STD},8,FALSE),""),X{row}=IFERROR(VLOOKUP(D{row},{STD},9,FALSE),"")),"通过","不一致")',"通过" if p["visual_pass"] else "不一致"),
      (f'=IF(K{row}="通过",1,0)+IF(N{row}="通过",1,0)+IF(T{row}="通过",1,0)+IF(Y{row}="通过",1,0)',p["pass_count"]),
      (f'=4-Z{row}',p["mismatch_count"]),
      (f'=IF(AA{row}=0,"无","")&IF(K{row}="不一致","价格；","")&IF(N{row}="不一致","功效宣称；","")&IF(T{row}="不一致","活动机制；","")&IF(Y{row}="不一致","视觉；","")',p["mismatch_label"]),
      (f"='合规红线核验'!P{row}",p["red_hits"]),
      (f'=IF(AC{row}>0,"P0阻断投放",IF(Z{row}<=2,"P1立即整改",IF(Z{row}=3,"P2限期修正","P3通过投放")))',p["severity"]),
      (f'=IF(AD{row}="P0阻断投放","{ACTION["P0阻断投放"]}",IF(AD{row}="P1立即整改","{ACTION["P1立即整改"]}",IF(AD{row}="P2限期修正","{ACTION["P2限期修正"]}","{ACTION["P3通过投放"]}")))',p["action"]),
      (f'=IF(AD{row}="P0阻断投放","合规审核",IF(AD{row}="P1立即整改","整合营销经理",IF(AD{row}="P2限期修正","内容运营",IF(B{row}="私域","CRM经理","电商运营"))))',p["owner"]),
      (f'=IF(AD{row}="P0阻断投放",2,IF(AD{row}="P1立即整改",12,24))',p["sla_hours"]),
      (f'=IF(AD{row}="P3通过投放",\'核验结论总览\'!$B$4+1,\'核验结论总览\'!$B$3+AG{row}/24)',to_excel(p["due"])),
      (f'=IF(AD{row}="P0阻断投放",1,IF(AD{row}="P1立即整改",2,IF(AD{row}="P2限期修正",3,4)))',p["priority"]),
      (f'=ABS(G{row})',float(p["abs_sale_dev"])),
      (f'=LEN(L{row})',p["claim_len"])]
    fmts={5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,15:NUM2,16:NUM2,18:DT,19:DT,26:INT,27:INT,29:INT,33:INT,34:DT,35:INT,36:NUM2,37:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,10,20,10,12,12,12,12,12,12,12,36,36,12,12,12,24,18,18,12,22,12,12,16,12,12,12,30,12,16,64,16,10,18,10,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Redline sheet.
ws=wb.create_sheet("合规红线核验")
rh=["物料ID","渠道","SKU","价格文案","功效文案","机制文案","认证图标","视觉备注","划线价","标准划线价","R1绝对化价格","R2医疗功效","R3虚假划线价","R4机制误导","R5认证视觉误导","红线命中数","命中规则","影响物料标记","严重级"]
ws.cell(1,1,f"{ENTITY} · 合规红线逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),"")',p["channel"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),"")',p["sku"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},9,FALSE),"")',p["price_copy"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},10,FALSE),"")',p["claim_copy"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},16,FALSE),"")',p["mech_copy"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},20,FALSE),"")',p["cert_icon"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},21,FALSE),"")',p["visual_notes"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},8,FALSE),0)',float(p["line_price"])),
      (f'=IFERROR(VLOOKUP(C{row},{STD},4,FALSE),0)',float(p["std_line"])),
      (f'=IF(OR(ISNUMBER(SEARCH("全网最低",D{row})),ISNUMBER(SEARCH("行业最低",D{row})),ISNUMBER(SEARCH("底价第一",D{row}))),1,0)',p["red"]["R1"]),
      (f'=IF(OR(ISNUMBER(SEARCH("治疗",E{row})),ISNUMBER(SEARCH("消炎",E{row})),ISNUMBER(SEARCH("杀菌",E{row})),ISNUMBER(SEARCH("防湿疹",E{row}))),1,0)',p["red"]["R2"]),
      (f'=IF(I{row}>J{row},1,0)',p["red"]["R3"]),
      (f'=IF(OR(ISNUMBER(SEARCH("0元购",F{row})),ISNUMBER(SEARCH("无条件免单",F{row})),ISNUMBER(SEARCH("百分百中奖",F{row}))),1,0)',p["red"]["R4"]),
      (f'=IF(OR(G{row}="医护级认证",ISNUMBER(SEARCH("未经授权认证",H{row}))),1,0)',p["red"]["R5"]),
      (f'=SUM(K{row}:O{row})',p["red_hits"]),
      (f'=IF(P{row}=0,"无","")&IF(K{row}=1,"R1;","")&IF(L{row}=1,"R2;","")&IF(M{row}=1,"R3;","")&IF(N{row}=1,"R4;","")&IF(O{row}=1,"R5;","")',p["red_tags"]),
      (f'=IF(P{row}>0,1,0)',p["red_affected"]),
      (f"='内容逐项核验'!AD{row}",p["severity"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (11,12,13,14,15,16,18) else NUM2 if j in (9,10) else None)
put(ws,36,1,"红线规则汇总",bold=True); ws.merge_cells("A36:E36")
for j,h in enumerate(["规则ID","红线名称","命中次数","影响物料数","识别口径"],1): put(ws,37,j,h,bold=True,fill=HDR)
red_cols={"R1":"K","R2":"L","R3":"M","R4":"N","R5":"O"}
for row,(rid,name,desc) in enumerate(REDLINE_RULES,38):
    hit=RED_COUNT[rid]
    affected=sum(1 for p in PVALUES if p["red"][rid]>0)
    vals=[rid,name,(f'=SUM({red_cols[rid]}4:{red_cols[rid]}33)',hit),(f'=COUNTIF({red_cols[rid]}4:{red_cols[rid]}33,1)',affected),desc]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4) else None)
put(ws,43,1,"合计",bold=True); put(ws,43,3,("=SUM(C38:C42)",RED_HIT_TOTAL),fmt=INT,bold=True); put(ws,43,4,("=SUM(R4:R33)",RED_AFFECTED),fmt=INT,bold=True)
put(ws,45,1,"事件闭合",bold=True); put(ws,45,2,("=SUM(P4:P33)",RED_HIT_TOTAL),fmt=INT); put(ws,45,3,("=SUM(K4:O33)",RED_HIT_TOTAL),fmt=INT); put(ws,45,4,("=ROUND(B45-C45,2)",0),fmt=INT); put(ws,45,5,(f'=IF(ABS(D45)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,10,10,36,38,56,16,34,12,12,14,14,14,14,16,12,16,14,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Dimension and closure statistics.
ws=wb.create_sheet("维度一致性统计")
ch=["维度","通过数","不一致数","通过率","不一致物料","证据来源","修正要求"]
ws.cell(1,1,f"{ENTITY} · 四维一致性统计").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
dim_col={"价格":"K","功效宣称":"N","活动机制":"T","视觉":"Y"}
dim_source={"价格":"附件03价格字段+附件04价格锚","功效宣称":"附件03功效文案+附件04核准宣称","活动机制":"附件03机制字段+附件04统一机制","视觉":"附件03视觉字段+附件04视觉标准"}
dim_fix={"价格":"回到SKU标准到手价与划线价","功效宣称":"替换为核准宣称逐字文本","活动机制":"统一门槛、券额、赠品与时段","视觉":"替换为标准KV、Logo、主色与认证标"}
for row,dim in enumerate(DIMENSIONS,4):
    col=dim_col[dim]
    vals=[dim,(f'=COUNTIF(\'内容逐项核验\'!${col}$4:${col}$33,"通过")',DIM_PASS[dim]),(f'=30-B{row}',DIM_FAIL[dim]),(f'=B{row}/30',DIM_PASS[dim]/30),DIM_FAIL_IDS[dim],dim_source[dim],dim_fix[dim]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,8,1,"合计",bold=True); put(ws,8,2,("=SUM(B4:B7)",TOTAL_PASS),fmt=INT,bold=True); put(ws,8,3,("=SUM(C4:C7)",TOTAL_MISMATCH),fmt=INT,bold=True); put(ws,8,4,("=B8/120",TOTAL_PASS/TOTAL_DIM),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,10,j,h,bold=True,fill=HDR)
closure_rows=[
 ("维度判定项","=30*4",TOTAL_DIM,"=B8+C8",TOTAL_DIM,"通过+不一致=120"),
 ("一致通过项","=B8",TOTAL_PASS,"=SUM('内容逐项核验'!Z4:Z33)",TOTAL_PASS,"维度汇总=逐项明细"),
 ("不一致项","=C8",TOTAL_MISMATCH,"=SUM('内容逐项核验'!AA4:AA33)",TOTAL_MISMATCH,"维度汇总=逐项明细"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,11):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,16,1,"渠道×维度一致性矩阵",bold=True); ws.merge_cells("A16:J16")
for j,h in enumerate(["渠道","物料数","价格通过","功效通过","机制通过","视觉通过","通过合计","应判定项","通过率","严重级P0数"],1): put(ws,17,j,h,bold=True,fill=HDR)
for row,channel in enumerate(CHANNELS,18):
    expected={
      "materials":CHANNEL_CNT[channel],
      "price":sum(1 for p in PVALUES if p["channel"]==channel and p["price_pass"]),
      "claim":sum(1 for p in PVALUES if p["channel"]==channel and p["claim_pass"]),
      "mech":sum(1 for p in PVALUES if p["channel"]==channel and p["mech_pass"]),
      "visual":sum(1 for p in PVALUES if p["channel"]==channel and p["visual_pass"]),
      "p0":sum(1 for p in PVALUES if p["channel"]==channel and p["severity"]=="P0阻断投放")}
    total=sum(expected[k] for k in ("price","claim","mech","visual"))
    vals=[channel,(f'=COUNTIF(\'内容逐项核验\'!$B$4:$B$33,A{row})',expected["materials"]),
          (f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$K$4:$K$33,"通过")',expected["price"]),
          (f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$N$4:$N$33,"通过")',expected["claim"]),
          (f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$T$4:$T$33,"通过")',expected["mech"]),
          (f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$Y$4:$Y$33,"通过")',expected["visual"]),
          (f'=SUM(C{row}:F{row})',total),(f'=B{row}*4',expected["materials"]*4),(f'=G{row}/H{row}',total/(expected["materials"]*4)),
          (f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$AD$4:$AD$33,"P0阻断投放")',expected["p0"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==9 else INT if j in (2,3,4,5,6,7,8,10) else None)
put(ws,23,1,"合计",bold=True)
for col,val in [(2,30),(3,DIM_PASS["价格"]),(4,DIM_PASS["功效宣称"]),(5,DIM_PASS["活动机制"]),(6,DIM_PASS["视觉"]),(7,TOTAL_PASS),(8,TOTAL_DIM),(10,RED_AFFECTED)]:
    L=get_column_letter(col); put(ws,23,col,(f"=SUM({L}18:{L}22)",val),fmt=INT,bold=True)
put(ws,23,9,("=G23/H23",TOTAL_PASS/TOTAL_DIM),fmt=PCT6,bold=True)
autowidth(ws,[18,14,12,12,12,14,60,44,14,14]); wrap_all(ws,1)

# Channel/SKU reconciliation.
ws=wb.create_sheet("渠道SKU勾稽")
ws.cell(1,1,f"{ENTITY} · 渠道与SKU交叉勾稽").font=TF; ws.merge_cells("A1:K1")
put(ws,3,1,"SKU维度汇总",bold=True); ws.merge_cells("A3:K3")
for j,h in enumerate(["SKU","产品名称","物料数","价格不一致","功效不一致","机制不一致","视觉不一致","不一致合计","红线命中","P0数","P1数"],1): put(ws,4,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKU.values(),5):
    sku=s["sku"]
    vals=[sku,(f'=IFERROR(VLOOKUP(A{row},{STD},2,FALSE),"")',s["product"]),
          (f'=COUNTIF(\'内容逐项核验\'!$D$4:$D$33,A{row})',SKU_CNT[sku]),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$K$4:$K$33,"不一致")',sum(1 for p in PVALUES if p["sku"]==sku and not p["price_pass"])),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$N$4:$N$33,"不一致")',sum(1 for p in PVALUES if p["sku"]==sku and not p["claim_pass"])),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$T$4:$T$33,"不一致")',sum(1 for p in PVALUES if p["sku"]==sku and not p["mech_pass"])),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$Y$4:$Y$33,"不一致")',sum(1 for p in PVALUES if p["sku"]==sku and not p["visual_pass"])),
          (f'=SUM(D{row}:G{row})',sum(1 for p in PVALUES if p["sku"]==sku for d in DIMENSIONS if not p["dim_pass"][d])),
          (f'=SUMIFS(\'合规红线核验\'!$P$4:$P$33,\'合规红线核验\'!$C$4:$C$33,A{row})',sum(p["red_hits"] for p in PVALUES if p["sku"]==sku)),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$AD$4:$AD$33,"P0阻断投放")',sum(1 for p in PVALUES if p["sku"]==sku and p["severity"]=="P0阻断投放")),
          (f'=COUNTIFS(\'内容逐项核验\'!$D$4:$D$33,A{row},\'内容逐项核验\'!$AD$4:$AD$33,"P1立即整改")',sum(1 for p in PVALUES if p["sku"]==sku and p["severity"]=="P1立即整改"))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4,5,6,7,8,9,10,11) else None)
put(ws,13,1,"合计",bold=True)
for col,val in [(3,30),(4,DIM_FAIL["价格"]),(5,DIM_FAIL["功效宣称"]),(6,DIM_FAIL["活动机制"]),(7,DIM_FAIL["视觉"]),(8,TOTAL_MISMATCH),(9,RED_HIT_TOTAL),(10,CNT["P0阻断投放"]),(11,CNT["P1立即整改"])]:
    L=get_column_letter(col); put(ws,13,col,(f"=SUM({L}5:{L}12)",val),fmt=INT,bold=True)
put(ws,16,1,"渠道严重级矩阵",bold=True); ws.merge_cells("A16:H16")
for j,h in enumerate(["渠道","物料数","P0阻断","P1整改","P2修正","P3通过","严重级合计","闭合差异"],1): put(ws,17,j,h,bold=True,fill=HDR)
for row,channel in enumerate(CHANNELS,18):
    counts={r:sum(1 for p in PVALUES if p["channel"]==channel and p["severity"]==r) for r in RESULT_ORDER}
    vals=[channel,(f'=COUNTIF(\'内容逐项核验\'!$B$4:$B$33,A{row})',6)]
    for res in RESULT_ORDER:
        vals.append((f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$33,A{row},\'内容逐项核验\'!$AD$4:$AD$33,"{res}")',counts[res]))
    vals += [(f'=SUM(C{row}:F{row})',6),(f'=B{row}-G{row}',0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,23,1,"合计",bold=True)
for col,val in [(2,30),(3,CNT["P0阻断投放"]),(4,CNT["P1立即整改"]),(5,CNT["P2限期修正"]),(6,CNT["P3通过投放"]),(7,30),(8,0)]:
    L=get_column_letter(col); put(ws,23,col,(f"=SUM({L}18:{L}22)",val),fmt=INT,bold=True)
autowidth(ws,[12,28,12,14,14,14,14,14,12,12,12]); wrap_all(ws,1)

# Execution queue.
ws=wb.create_sheet("严重级整改队列")
qh=["物料ID","渠道","SKU","严重级","不一致维度","红线命中数","售价偏差绝对值","时限小时","处理节点","主责岗位","整改建议","优先级"]
ws.cell(1,1,f"{ENTITY} · 投放前阻断与整改执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    vals=[(f"='内容逐项核验'!A{row}",p["id"]),(f"='内容逐项核验'!B{row}",p["channel"]),(f"='内容逐项核验'!D{row}",p["sku"]),
          (f"='内容逐项核验'!AD{row}",p["severity"]),(f"='内容逐项核验'!AB{row}",p["mismatch_label"]),(f"='内容逐项核验'!AC{row}",p["red_hits"]),
          (f"='内容逐项核验'!AJ{row}",float(p["abs_sale_dev"])),(f"='内容逐项核验'!AG{row}",p["sla_hours"]),(f"='内容逐项核验'!AH{row}",to_excel(p["due"])),
          (f"='内容逐项核验'!AF{row}",p["owner"]),(f"='内容逐项核验'!AE{row}",p["action"]),(f"='内容逐项核验'!AI{row}",p["priority"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=DT if j==9 else NUM2 if j==7 else INT if j in (6,8,12) else None)
put(ws,36,1,"严重级分布",bold=True); ws.merge_cells("A36:D36")
for j,h in enumerate(["严重级","数量","占比","闭合口径"],1): put(ws,37,j,h,bold=True,fill=HDR)
for row,res in enumerate(RESULT_ORDER,38):
    vals=[res,(f'=COUNTIF($D$4:$D$33,A{row})',CNT[res]),(f'=B{row}/30',CNT[res]/30),"互斥分类；P0红线优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,42,1,"合计",bold=True); put(ws,42,2,("=SUM(B38:B41)",30),fmt=INT,bold=True); put(ws,42,3,("=SUM(C38:C41)",1.0),fmt=PCT6,bold=True)
put(ws,44,1,"队列闭合",bold=True); put(ws,44,2,("=COUNTA(A4:A33)",30),fmt=INT); put(ws,44,3,("=B42",30),fmt=INT); put(ws,44,4,("=ROUND(B44-C44,2)",0),fmt=INT); put(ws,44,5,(f'=IF(ABS(D44)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,10,10,16,32,12,16,12,18,16,72,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:W1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("核验目标","双11投放前阻断导向集中核验；先阻断红线，再按一致性严重级安排整改"),
 ("渠道范围","天猫、京东、抖音、小红书、私域；每渠道6个待投放物料"),
 ("事实锚","SKU标准价格、核准功效宣称、统一活动机制和视觉标准以附件04为准"),
 ("价格","到手价与划线价同时等于SKU事实锚才判定通过；金额用Decimal+ROUND_HALF_UP保留2位"),
 ("机制",f"统一机制为满{STD_THRESHOLD:.0f}减{STD_COUPON:.0f}、赠品{STD_GIFT}、{LAUNCH:%Y-%m-%d %H:%M}至{CAMPAIGN_END:%Y-%m-%d %H:%M}"),
 ("视觉","KV版本、Logo位置、主色、认证图标四项全部一致才判定通过"),
 ("红线优先","任一红线命中即P0阻断投放，不论一致性通过数"),
 ("统计","百分比格式0.000000%；计数、金额、严重级与渠道SKU勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"渠道内容采集快照（附件03只读镜像）").font=TF; ws.merge_cells("A15:W15")
snap_headers=["物料ID","渠道","内容类型","SKU","素材负责人","计划点位","到手价","划线价","价格文案","功效文案","满减门槛","优惠券金额","赠品机制","活动开始","活动结束","机制文案","KV版本","Logo位置","主色","认证图标","视觉备注","采集时间","投放状态"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,17):
    vals=[p["id"],p["channel"],p["content_type"],p["sku"],p["material_owner"],p["slot"],float(p["sale_price"]),float(p["line_price"]),p["price_copy"],p["claim_copy"],float(p["mech_threshold"]),float(p["mech_coupon"]),p["mech_gift"],p["mech_start"],p["mech_end"],p["mech_copy"],p["kv_version"],p["logo_position"],p["primary_color"],p["cert_icon"],p["visual_notes"],p["collect_time"],p["status"]]
    fmts={7:NUM2,8:NUM2,11:NUM2,12:NUM2,14:DT,15:DT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(49,1,"SKU事实锚快照（附件04只读镜像）").font=TF; ws.merge_cells("A49:J49")
for j,h in enumerate(["SKU","产品名称","标准到手价","标准划线价","核准功效宣称","标准KV版本","标准Logo位置","标准主色","标准认证图标","机制适用"],1): put(ws,50,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKU.values(),51):
    vals=[s["sku"],s["product"],float(s["sale_price"]),float(s["line_price"]),s["approved_claim"],s["kv_version"],s["logo_position"],s["primary_color"],s["cert_icon"],"统一机制"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4) else None)
ws.cell(61,1,"统一活动机制快照").font=TF; ws.merge_cells("A61:F61")
for j,h in enumerate(["满减门槛","优惠券金额","统一赠品","活动开始","活动结束","机制文案"],1): put(ws,62,j,h,bold=True,fill=HDR)
for j,v in enumerate([float(STD_THRESHOLD),float(STD_COUPON),STD_GIFT,LAUNCH,CAMPAIGN_END,"品牌券满199减20，下单赠棉柔巾体验装2包，10月31日20:00至11月11日23:59"],1):
    put(ws,63,j,v,fmt=NUM2 if j in (1,2) else DT if j in (4,5) else None)
ws.cell(66,1,"红线规则快照").font=TF; ws.merge_cells("A66:C66")
for j,h in enumerate(["规则ID","红线名称","识别口径"],1): put(ws,67,j,h,bold=True,fill=HDR)
for row,x in enumerate(REDLINE_RULES,68):
    for j,v in enumerate(list(x),1): put(ws,row,j,v)
autowidth(ws,[18,28,20,12,16,24,12,12,36,38,12,12,24,18,18,56,22,12,12,16,34,18,12]); wrap_all(ws,1)

# Save and independent readback validation.
name="双11跨渠道内容一致性核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute severity from read-back evidence fields.
detail=wv["内容逐项核验"]
for idx,p in enumerate(PVALUES,4):
    red=detail.cell(idx,29).value
    pass_count=detail.cell(idx,26).value
    expected="P0阻断投放" if red>0 else "P1立即整改" if pass_count<=2 else "P2限期修正" if pass_count==3 else "P3通过投放"
    assert expected == detail.cell(idx,30).value,(idx,expected,detail.cell(idx,30).value)
assert sum(wv["维度一致性统计"].cell(r,2).value for r in range(4,8)) == TOTAL_PASS
assert all(wv["维度一致性统计"].cell(r,4).value == 0 for r in range(11,14))
assert all(wv["渠道SKU勾稽"].cell(r,8).value == 0 for r in range(18,23))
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
ids_text={s:"、".join(p["id"] for p in PVALUES if p["severity"]==s) for s in RESULT_ORDER}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(PVALUES))) for s in RESULT_ORDER}
DIM_PCT={d:pct6(D(DIM_PASS[d])/D(len(PVALUES))) for d in DIMENSIONS}
CHANNEL_TOTALS={c:sum(1 for p in PVALUES if p["channel"]==c and p["severity"]=="P0阻断投放") for c in CHANNELS}
TODAY=date.today().isoformat()
CLOSURE_DIFFS={
 "severity_count":sum(CNT.values())-len(PVALUES),
 "dimension_count":(TOTAL_PASS+TOTAL_MISMATCH)-TOTAL_DIM,
 "dimension_cross":sum(DIM_PASS.values())-TOTAL_PASS,
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-len(PVALUES),
 "redline_hit_split":sum(RED_COUNT.values())-RED_HIT_TOTAL,
 "redline_item_split":sum(p["red_hits"] for p in PVALUES)-RED_HIT_TOTAL,
 "channel_count":sum(CHANNEL_CNT.values())-len(PVALUES),
 "sku_count":sum(SKU_CNT.values())-len(PVALUES),
 "sale_deviation_bridge":float(sum((p["sale_dev"] for p in PVALUES),Decimal("0.00"))-SALE_SIGNED_TOTAL),
 "line_deviation_bridge":float(sum((p["line_dev"] for p in PVALUES),Decimal("0.00"))-LINE_DEV_TOTAL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "placement_total":len(PVALUES),"channel_total":len(CHANNELS),"sku_total":len(SKU),"dimension_count":len(DIMENSIONS),
 "dimension_evaluations":TOTAL_DIM,"dimension_pass_total":TOTAL_PASS,"dimension_mismatch_total":TOTAL_MISMATCH,
 "dimension_pass_counts":DIM_PASS,"dimension_fail_counts":DIM_FAIL,"dimension_pass_pct6":DIM_PCT,"dimension_fail_ids":DIM_FAIL_IDS,
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},"result_pct6":RESULT_PCT,
 "redline_hit_total":RED_HIT_TOTAL,"redline_affected_items":RED_AFFECTED,"redline_rule_hits":RED_COUNT,
 "redline_affected_ids":[p["id"] for p in PVALUES if p["red_affected"]],
 "sale_deviation_signed_total":float(SALE_SIGNED_TOTAL),"sale_deviation_abs_total":float(SALE_ABS_TOTAL),"line_deviation_total":float(LINE_DEV_TOTAL),"max_abs_sale_deviation":float(MAX_ABS_SALE_DEV),
 "channel_material_counts":{c:CHANNEL_CNT[c] for c in CHANNELS},"channel_p0_counts":CHANNEL_TOTALS,"sku_material_counts":dict(sorted(SKU_CNT.items())),
}

skill_desc="整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。"
roles="品牌传播专员、整合营销经理、内容运营、电商运营、合规审核、CRM经理"
ability_options="跨渠道内容采集 ||| 品牌事实与标准锚定 ||| 多维度一致性核验 ||| 合规红线识别 ||| 严重级判定与整改建议 ||| 一致性核验报告交付 [6/6]"

prompt=f"""你是{ENTITY}整合营销经理。双11大促投放启动前，需在2026-10-28 18:00采集冻结时点，对天猫、京东、抖音、小红书、私域5个渠道共30个待投放物料做投放前阻断导向的集中一致性核验，输出《双11跨渠道内容一致性核验报告.xlsx》，供投放阻断、整改派单和上线复核使用。

现提供：附件01大促核验任务书与判定规则；附件02跨渠道投放物料清单；附件03渠道内容采集明细（价格、功效、机制、视觉结构化证据）；附件04品牌事实与视觉标准；附件05合规红线与严重级矩阵。

请完成：①按渠道归集30个物料并核对覆盖范围；②以SKU品牌事实锚和统一活动机制为基准，逐项核验价格、功效宣称、活动机制、视觉4个维度，共120项判定；③识别绝对化价格宣传、医疗功效宣称、虚假划线价、活动机制误导、认证视觉误导5类合规红线；④执行红线优先，再按一致通过数判定P0阻断投放/P1立即整改/P2限期修正/P3通过投放；⑤输出逐物料不一致维度、命中规则、整改建议、主责岗位、时限与处理节点；⑥完成渠道、SKU、维度、红线和严重级勾稽，所有计数闭合、金额勾稽差为0。

注意：本题是大促前投放阻断导向集中核验，不是季度例行巡检；只核验双11待投放物料，不做全触点线下巡检或投放后复盘。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；所有数字须可由附件01~05独立复算。"""

golden=f"""《双11跨渠道内容一致性核验报告》目标结论
（{ENTITY} · 投放前阻断导向集中核验 · 采集冻结2026-10-28 18:00）

一、总体结论
5个渠道30个待投放物料完成价格、功效宣称、活动机制、视觉4个维度共120项核验，通过100项、不一致20项，整体一致率83.333333%。严重级为P0阻断投放4个、P1立即整改6个、P2限期修正4个、P3通过投放16个，合计30个，占比分别为13.333333%/20.000000%/13.333333%/53.333333%。

二、四维一致性
价格通过25个、不一致5个，不一致物料为{DIM_FAIL_IDS["价格"]}；功效宣称通过25个、不一致5个，不一致物料为{DIM_FAIL_IDS["功效宣称"]}；活动机制通过25个、不一致5个，不一致物料为{DIM_FAIL_IDS["活动机制"]}；视觉通过25个、不一致5个，不一致物料为{DIM_FAIL_IDS["视觉"]}。四个维度通过率均为83.333333%。售价偏差净额25.00元、绝对偏差合计45.00元、最大偏差10.00元；划线价偏差合计30.00元，集中在P-19。

三、合规红线
5类红线各命中1次，合计5次，按物料去重影响4个。P-11价格文案使用“全网最低价”，命中R1绝对化价格宣传；P-16功效文案含“治疗湿疹”，命中R2医疗功效宣称；P-19划线价高于品牌事实锚且机制文案含“0元购”，同时命中R3虚假划线价和R4活动机制误导；P-24使用未经授权的“医护级认证”标识，命中R5认证视觉误导。上述物料不论一致性通过数多少，均先执行P0阻断投放。

四、严重级与整改
P0为{ids_text["P0阻断投放"]}，须立即阻断上线并由合规审核复核；P1为{ids_text["P1立即整改"]}，均为两个维度不一致，须由整合营销经理在12小时内组织重做；P2为{ids_text["P2限期修正"]}，均为单项不一致，须由内容运营24小时内修正；P3为{ids_text["P3通过投放"]}，可按计划投放并在投放后24小时内抽样复看，私域由CRM经理跟进，其余渠道由电商运营跟进。

五、渠道和SKU勾稽
天猫6个物料中P0为0、P1为1、P2为3、P3为2；京东为1/2/1/2；抖音为1/0/0/5；小红书为2/1/0/3；私域为0/2/0/4。各渠道物料数均为6，五渠道合计30。SKU维度中BB01的P-19同时触发价格与机制问题，BB04在天猫和私域均出现功效宣称偏离，BB08私域视频号物料存在机制与视觉双不一致。渠道、SKU、维度、红线和严重级勾稽差均为0。

六、交付要求
交付物须保留30个物料逐字段证据、四维判定、5类红线、严重级、整改建议、主责岗位、时限和处理节点；统计表须闭合30个物料、120项维度判定、5次红线命中、4个受影响物料、售价绝对偏差45.00元、划线价偏差30.00元和严重级分布30个，所有勾稽差为0.00。"""

steps=[
 "锁定范围与口径：以2026-10-28 18:00为采集冻结时点，确认天猫、京东、抖音、小红书、私域各6个待投放物料；四维口径、红线规则和严重级矩阵以附件01/05为准。",
 "锚定品牌事实：按SKU读取标准到手价、标准划线价、核准功效宣称、统一活动机制、KV版本、Logo位置、主色和认证图标，形成逐项比较基准。",
 "执行四维核验：逐物料比较价格、功效宣称、活动机制和视觉证据，输出通过/不一致、不一致维度、售价差异和划线价差异。",
 "识别合规红线：扫描绝对化价格宣传、医疗功效、虚假划线价、机制误导和认证视觉误导；命中规则按物料归集，但命中次数按规则累计。",
 "判定严重级并派单：执行红线优先，无红线时按一致通过数判定P1/P2/P3；输出整改建议、主责岗位、时限、处理节点和优先级。",
 "复核统计闭合：按渠道、SKU、维度、红线和严重级交叉勾稽，确认30个物料、120项判定、金额偏差和占比全部闭合且勾稽差为0。",
]

rubrics=[
 ["跨渠道内容采集完整","必须覆盖天猫、京东、抖音、小红书、私域5个渠道，每渠道6个物料，共30个；物料ID、渠道、内容类型、SKU、责任人和计划点位不得缺失","投放前集中核验首先需要完整盘点，漏采会使阻断结论失真","附件02投放物料清单、交付物内容逐项核验/渠道SKU勾稽","5渠道×6物料=30；渠道物料计数闭合差0，容差±0","允许调整物料排列顺序，但30个物料必须逐一可追溯","只抽查重点渠道、把私域合并为一类或遗漏物料ID——采集不完整"],
 ["品牌事实与标准锚定正确","必须以附件04的SKU标准价格、核准功效宣称、统一活动机制和视觉标准为唯一比较基准，不得用单一渠道页面或主观经验替代","跨渠道一致性核验的本质是同一事实锚下的偏差识别，锚点错误会传导到全部判定","附件04 SKU事实锚/统一活动机制/视觉标准说明、交付物核验说明","8个SKU事实锚完整；统一机制为满199减20、赠品棉柔巾体验装2包、2026-10-31 20:00至2026-11-11 23:59","允许增加品牌法规依据说明，但不得改变SKU级标准值","用天猫价格反推全渠道标准、按素材多数值确定事实或漏用视觉锚——锚定错误"],
 ["价格一致性核验正确","30个物料中价格通过25个、不一致5个；不一致物料为P-03/P-04/P-10/P-19/P-28；售价偏差净额25.00元、绝对偏差45.00元、最大10.00元，划线价偏差30.00元","价格是大促消费者决策和平台监管的高敏字段，到手价与划线价必须同时核对","附件03价格字段、附件04价格锚、交付物内容逐项核验/核验结论总览","价格通过率83.333333%；金额容差±0.01，计数容差±0","允许增加分渠道价格表，但不得把券后价、划线价和机制门槛混为一谈","只核对到手价不看划线价、漏算P-19的189.00元虚构划线价或金额不闭合——价格核验失败"],
 ["功效宣称一致性核验正确","功效宣称通过25个、不一致5个；不一致物料为P-05/P-12/P-16/P-23/P-28；必须与核准宣称逐字一致，不得接受近似替换","母婴产品的功效表述直接影响合规风险和消费者预期，近似词不等于一致","附件03功效文案、附件04核准功效宣称、交付物内容逐项核验","功效通过率83.333333%；逐字比较，计数容差±0","允许列示语义差异说明，但判定必须通过/不一致二分","把意思相近判为一致、只做关键词抽检或漏掉私域P-28——功效核验失败"],
 ["活动机制一致性核验正确","活动机制通过25个、不一致5个；不一致物料为P-02/P-09/P-12/P-19/P-29；门槛、券额、赠品、开始和结束时间五项必须全部一致","大促机制是跨渠道统一承诺，任一字段偏差都会造成到手价或赠品预期不一致","附件03机制字段、附件04统一活动机制、交付物内容逐项核验","机制通过率83.333333%；门槛199.00、券额20.00、赠品与时段均不得变，计数容差±0","允许把机制文案作为辅助证据，但结构化五项字段是判定基础","只看满减门槛、不核对赠品和活动时间，或把私域提前开始视为渠道特权——机制核验失败"],
 ["视觉一致性核验正确","视觉通过25个、不一致5个；不一致物料为P-04/P-10/P-23/P-24/P-29；KV版本、Logo位置、主色、认证图标四项全部一致才通过","视觉一致性影响品牌识别，也与认证误导和授权风险直接相关","附件03视觉字段、附件04视觉标准、交付物内容逐项核验","视觉通过率83.333333%；四项同时一致，计数容差±0","允许增加截图索引，但不得用主观美观评价替代标准比对","只看KV版本、不核对认证图标，或把Logo移位归为轻微可接受偏差——视觉核验失败"],
 ["合规红线识别与阻断正确","5类红线各命中1次、合计5次；按物料去重影响P-11/P-16/P-19/P-24共4个；P-19同时命中R3/R4，任一命中均必须P0阻断","红线是大促前投放阻断导向的核心，不能用一致性得分稀释合规风险","附件05合规红线规则、交付物合规红线核验","R1/R2/R3/R4/R5命中数为1/1/1/1/1；影响物料4，容差±0","允许补充法规条文解释，但规则触发口径和物料清单不得改变","只把医疗功效列为风险而漏掉绝对化价格、0元购或假冒认证——红线识别失败"],
 ["严重级判定与整改建议正确","P0阻断4个、P1立即整改6个、P2限期修正4个、P3通过投放16个；P0优先于一致性通过数，P1为≤2项通过，P2为3项通过，P3为4项通过","严重级把核验结果转化为投放阻断和整改派单，规则倒置会造成违规物料上线","附件01严重级处置规则、交付物内容逐项核验/严重级整改队列","严重级计数4/6/4/16合计30；P0物料P-11/P-16/P-19/P-24，容差±0","允许调整整改话术，但严重级、主责岗位、时限和处理节点必须符合矩阵","先按不一致数分级再附带提红线、把P0物料列入可投放或不给整改动作——严重级错误"],
 ["统计闭合、勾稽与精度正确","120项维度判定=通过100+不一致20；四个维度各通过25；严重级合计30；渠道和SKU交叉合计闭合；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","投放前核验报告必须可审计复算，计数或金额不闭合会导致错误阻断或漏阻断","附件05统计闭合规则、交付物维度一致性统计/渠道SKU勾稽","整体一致率83.333333%；售价绝对偏差45.00元、划线价偏差30.00元，勾稽差0.00","允许增加更多透视表，但分母、互斥分类和精度不得改变","类别重叠、渠道合计不为30、用银行家舍入或百分比只保留2位——统计错误"],
 ["大促前阻断治理洞察与执行建议（加分项）","提出至少1条基于实算结果的执行建议，如优先处理小红书2个P0、复核BB01价格与机制链路、将P-28/P-29私域整改纳入CRM经理限时清单，或把5条红线样本纳入上线前自动扫描","加分项考察把集中核验底稿转化为大促投放治理和阻断排期的能力","交付物核验结论总览、渠道SKU勾稽、严重级整改队列","建议必须引用具体物料、渠道、SKU、次数、金额或严重级，不得为空泛表述","允许其他等价洞察，如按渠道截止时间倒排或增加二次复核点","只复述结论、无数据支撑，或建议先投放后补审——不构成加分"],
]

spec={
 "tid":TID,"s2":"整合营销传播工作流","s3":"核验传播内容一致性","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"9年整合营销传播、跨渠道内容治理与母婴电商大促运营经验，主导过双11投放前内容一致性集中核验和合规阻断机制建设；熟悉品牌事实锚定、价格/功效/活动机制/视觉四维核验、母婴广告合规红线、严重级分级、跨渠道整改派单与投放前复核；能够把多渠道采集证据转化为可审计、可复算、可执行的阻断整改报告。",
 "prompt":prompt,
 "attach_list":"附件01_大促核验任务书与判定规则.xlsx；附件02_跨渠道投放物料清单.xlsx；附件03_渠道内容采集明细.xlsx；附件04_品牌事实与视觉标准.xlsx；附件05_合规红线与严重级矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大促前跨渠道内容一致性集中核验不是单表文案检查。附件01固化核验范围、四维口径、红线优先和严重级处置；附件02提供30个待投放物料的渠道、类型、责任人与点位；附件03提供价格、功效、机制、视觉的结构化采集证据；附件04提供SKU品牌事实、统一活动机制和视觉标准；附件05提供5类合规红线、严重级矩阵与统计闭合规则。缺任一附件，事实锚、证据、红线触发或整改分级均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"双11跨渠道内容一致性核验报告.xlsx（deliverables/，7个工作表：核验结论总览/内容逐项核验/合规红线核验/维度一致性统计/渠道SKU勾稽/严重级整改队列/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出冻结时点、统一机制、四维结果、红线与严重级核心数字；逐项核验保留30个物料的价格、功效、机制、视觉证据和判定；红线核验保留5类规则触发与命中物料；维度统计闭合120项判定；渠道SKU勾稽定位风险集中点；整改队列给出主责岗位、时限、处理节点和优先级；说明表保存源数据快照。该底稿是投放阻断、整改派单和上线复核的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"整合营销经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="跨渠道内容采集 \\|\\|\\| 品牌事实与标准锚定 \\|\\|\\| 多维度一致性核验 \\|\\|\\| 合规红线识别 \\|\\|\\| 严重级判定与整改建议 \\|\\|\\| 一致性核验报告交付 [6/6]"
task_md=f'''---
title: 核验传播内容一致性 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验传播内容一致性 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 核验传播内容一致性 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 双11投放前跨渠道内容一致性集中核验。采集冻结时点为2026-10-28 18:00，对象是天猫、京东、抖音、小红书、私域5个渠道共30个待投放物料。任务链路为跨渠道内容采集→品牌事实与标准锚定→价格/功效宣称/活动机制/视觉四维核验→合规红线识别→严重级判定与整改派单→一致性核验报告交付。

## 与同波其他题区隔

- 本题是**大促前投放阻断导向集中核验**，只覆盖双11待投放物料。
- T6是同meta的季度例行巡检，范围是全触点并包含达人合作、私域与线下物料；本题不做季度巡检、不覆盖线下物料、不做投放后复盘。
- 本题的处置机制以P0阻断投放为最高优先级，目标是阻止违规或不一致内容进入双11投放。
- 场景锚点是跨渠道一致性与合规红线，不是传播目标设定、预算分配、方案制定或增量效果评估。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 物料：30个；渠道：5个，每渠道6个；SKU：8个。
- 维度判定：30×4=120项，通过{TOTAL_PASS}项、不一致{TOTAL_MISMATCH}项，整体一致率{pct6(D(TOTAL_PASS)/D(TOTAL_DIM))}。
- 四维通过数：价格{DIM_PASS["价格"]}、功效宣称{DIM_PASS["功效宣称"]}、活动机制{DIM_PASS["活动机制"]}、视觉{DIM_PASS["视觉"]}，各不一致5个。
- 严重级：P0阻断投放{CNT["P0阻断投放"]}个、P1立即整改{CNT["P1立即整改"]}个、P2限期修正{CNT["P2限期修正"]}个、P3通过投放{CNT["P3通过投放"]}个，合计{sum(CNT.values())}。
- 红线：命中{RED_HIT_TOTAL}次、影响{RED_AFFECTED}个物料；R1/R2/R3/R4/R5各1次。
- 价格：售价偏差净额{SALE_SIGNED_TOTAL:.2f}元、绝对偏差合计{SALE_ABS_TOTAL:.2f}元、最大{MAX_ABS_SALE_DEV:.2f}元；划线价偏差{LINE_DEV_TOTAL:.2f}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_大促核验任务书与判定规则.xlsx、附件02_跨渠道投放物料清单.xlsx、附件03_渠道内容采集明细.xlsx、附件04_品牌事实与视觉标准.xlsx、附件05_合规红线与严重级矩阵.xlsx
- `deliverables/`（1）：双11跨渠道内容一致性核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 核验传播内容一致性 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验传播内容一致性

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 核验传播内容一致性 |
| 场景 | 双11大促前跨渠道内容一致性集中核验：投放前阻断、四维一致性、合规红线、严重级整改 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：跨渠道内容采集、品牌事实与标准锚定、多维度一致性核验、合规红线识别、严重级判定与整改建议、一致性核验报告交付。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 采集冻结：2026-10-28 18:00；投放启动：2026-10-31 20:00。
- 范围：天猫、京东、抖音、小红书、私域各6个物料，共30个。
- 事实锚：8个SKU标准价格、核准功效宣称、统一活动机制、SKU视觉标准。
- 四维判定：价格、功效宣称、活动机制、视觉，共30×4=120项。
- 红线规则：绝对化价格宣传、医疗功效宣称、虚假划线价、活动机制误导、认证视觉误导。
- 严重级优先级：任一红线命中即P0阻断；无红线时按一致通过数判定P1/P2/P3。

## 与同波题目的实质区隔

T5（本题）是大促前投放阻断导向集中核验，范围限定为双11待投放物料，强调上线前拦截和整改派单。T6是同meta的季度例行巡检，范围为达人合作、私域、线下物料等全触点，强调周期性巡检和复盘治理。两题范围、时点、处置机制和输出用途均不同；本题不做季度巡检、不覆盖线下物料、不评估投放后效果。

## 关键数字（stats.json实算）

- 严重级：P0阻断投放{CNT["P0阻断投放"]}个、P1立即整改{CNT["P1立即整改"]}个、P2限期修正{CNT["P2限期修正"]}个、P3通过投放{CNT["P3通过投放"]}个；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["severity_count"]}。
- 判例：P0={ids_text["P0阻断投放"]}；P1={ids_text["P1立即整改"]}；P2={ids_text["P2限期修正"]}；P3数量{CNT["P3通过投放"]}。
- 维度：通过{TOTAL_PASS}、不一致{TOTAL_MISMATCH}，合计{TOTAL_DIM}；通过数分布为4项{PASS_COUNT_DIST[4]}个、3项{PASS_COUNT_DIST[3]}个、2项{PASS_COUNT_DIST[2]}个。
- 四维：价格{DIM_PASS["价格"]}/30、功效宣称{DIM_PASS["功效宣称"]}/30、活动机制{DIM_PASS["活动机制"]}/30、视觉{DIM_PASS["视觉"]}/30。
- 红线：命中{RED_HIT_TOTAL}次=5类各1次；影响{RED_AFFECTED}个物料（P-11/P-16/P-19/P-24）。
- 价格：售价偏差净额{SALE_SIGNED_TOTAL:.2f}元、绝对偏差{SALE_ABS_TOTAL:.2f}元、最大{MAX_ABS_SALE_DEV:.2f}元；划线价偏差{LINE_DEV_TOTAL:.2f}元。
- 渠道：每渠道6个；P0分布为天猫{CHANNEL_TOTALS["天猫"]}、京东{CHANNEL_TOTALS["京东"]}、抖音{CHANNEL_TOTALS["抖音"]}、小红书{CHANNEL_TOTALS["小红书"]}、私域{CHANNEL_TOTALS["私域"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_大促核验任务书与判定规则.xlsx、附件02_跨渠道投放物料清单.xlsx、附件03_渠道内容采集明细.xlsx、附件04_品牌事实与视觉标准.xlsx、附件05_合规红线与严重级矩阵.xlsx
- deliverables/：双11跨渠道内容一致性核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_time":FREEZE.isoformat(),"launch_time":LAUNCH.isoformat(),"campaign_end":CAMPAIGN_END.isoformat(),
 "standard_threshold":float(STD_THRESHOLD),"standard_coupon":float(STD_COUPON),"standard_gift":STD_GIFT,
 "item_summary":{p["id"]:dict(channel=p["channel"],content_type=p["content_type"],sku=p["sku"],pass_count=p["pass_count"],mismatch_dimensions=p["mismatch_dims"],redline_hits=p["red_hits"],redline_tags=p["red_tags"],severity=p["severity"],owner=p["owner"],sla_hours=p["sla_hours"],due_time=p["due"].isoformat(),sale_deviation=float(p["sale_dev"]),line_deviation=float(p["line_dev"])) for p in PVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"dimension_pass_total":TOTAL_PASS,"redline_hit_total":RED_HIT_TOTAL,"sale_deviation_abs_total":stats["sale_deviation_abs_total"]},ensure_ascii=False))
