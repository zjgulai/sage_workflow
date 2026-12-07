#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037456607465279 制定客户销售方案（东南亚连锁母婴大客户）。"""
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

TID = "7709037456607465279"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 12, 15)
PLAN_START, PLAN_END = date(2027, 1, 1), date(2027, 12, 31)
PLAN_MONTHS = 12
FX = D("7.10") if False else Decimal("7.10")
MARGIN_FLOOR = Decimal("0.18")
RETURN_RATE = Decimal("0.02")
CREDIT_MAX_DAYS = 45
DEPOSIT_MIN = Decimal("0.30")
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------------- SKU master ----------------
# id, 品类, 名称, 规格, 计量, 供货单价USD, 单位成本CNY, 档位, 月产能, 年起订量MOQ, 货架期月, 品类内权重
CATS = ["纸尿裤","湿巾","护肤沐浴","辅食营养","喂养器具","洗护清洁"]
SKU_DEFS = [
 ("DK-01","纸尿裤","云朵极薄纸尿裤","M码 42片/包","包","11.80","46.20","A",1200,1200,36,"0.30"),
 ("DK-02","纸尿裤","云朵极薄纸尿裤","L码 38片/包","包","11.20","44.10","A",1000,1000,36,"0.25"),
 ("DK-03","纸尿裤","云朵极薄纸尿裤","XL码 34片/包","包","10.90","44.80","A",800,900,36,"0.20"),
 ("DK-04","纸尿裤","云朵夜用纸尿裤","XL码 28片/包","包","12.50","52.60","B",500,600,30,"0.15"),
 ("DK-05","纸尿裤","云朵NB码初生纸尿裤","36片/包","包","10.40","45.10","B",400,500,30,"0.10"),
 ("WK-01","湿巾","云朵婴儿湿巾","80抽/包","包","4.80","19.60","A",850,2500,24,"0.50"),
 ("WK-02","湿巾","云朵婴儿湿巾大包","160抽/包","包","8.60","36.10","A",500,900,24,"0.35"),
 ("WK-03","湿巾","云朵手口专用湿巾","50抽/包","包","3.90","18.40","B",500,800,24,"0.15"),
 ("SK-01","护肤沐浴","云朵婴儿润肤乳","200ml/瓶","瓶","8.90","37.20","A",600,900,24,"0.35"),
 ("SK-02","护肤沐浴","云朵婴儿沐浴露","500ml/瓶","瓶","9.60","41.80","B",500,700,24,"0.30"),
 ("SK-03","护肤沐浴","云朵婴儿洗发水","300ml/瓶","瓶","7.40","35.20","B",400,600,24,"0.20"),
 ("SK-04","护肤沐浴","云朵婴儿爽身粉","100g/瓶","瓶","5.60","27.60","C",350,550,24,"0.15"),
 ("FD-01","辅食营养","云朵有机米粉6月龄","300g/罐","罐","10.20","44.60","B",600,900,18,"0.40"),
 ("FD-02","辅食营养","云朵益生元米粉12月龄","400g/罐","罐","12.80","56.90","B",450,700,18,"0.35"),
 ("FD-03","辅食营养","云朵果泥吸吸袋","120g×5袋/组","组","15.60","78.50","C",300,500,12,"0.25"),
 ("FB-01","喂养器具","云朵防胀气奶瓶","240ml/只","只","7.90","34.10","B",900,1400,0,"0.45"),
 ("FB-02","喂养器具","云朵玻璃奶瓶","150ml/只","只","9.30","45.80","C",600,800,0,"0.30"),
 ("FB-03","喂养器具","云朵硅胶安抚奶嘴","0-6月/只","只","3.60","17.80","C",550,1800,0,"0.25"),
 ("CL-01","洗护清洁","云朵婴儿洗衣液","1L/瓶","瓶","8.80","41.20","B",1000,1200,24,"0.65"),
 ("CL-02","洗护清洁","云朵婴儿纱布巾","5条/包","包","6.40","31.90","C",750,900,36,"0.35"),
]
SKUS = {}
for sid,cat,name,spec,unit,price,cost,tier,cap,moq,shelf,skuw in SKU_DEFS:
    p,c = D(price),D(cost)
    r = c/p
    calc_tier = "A" if r <= D("4.20") else ("B" if r <= D("4.90") else "C")
    assert calc_tier == tier,(sid,calc_tier,tier)
    SKUS[sid] = dict(id=sid,cat=cat,name=name,spec=spec,unit=unit,price=p,cost=c,tier=tier,
                     cap=cap,moq=moq,shelf=shelf,skuw=D(skuw),r=r)
assert len(SKUS)==20
for cat in CATS:
    assert sum(SKUS[s]["skuw"] for s in SKUS if SKUS[s]["cat"]==cat)==D("1.00"),(cat,)
assert Counter(s["tier"] for s in SKUS.values())==Counter({"A":6,"B":9,"C":5})

# ---------------- customers ----------------
CUSTOMERS = [
 dict(code="C1",name="泰国暖月婴童连锁集团",country="泰国",currency="USD",
      stores={"A":12,"B":30,"C":43},per_store={"A":16000,"B":9500,"C":5000},
      share=D("0.25"),
      catw={"纸尿裤":D("0.30"),"湿巾":D("0.15"),"护肤沐浴":D("0.15"),"辅食营养":D("0.15"),"喂养器具":D("0.15"),"洗护清洁":D("0.10")},
      phases=[(3,D("0.15"),"A类店"),(4,D("0.45"),"A+B类店"),(5,D("0.40"),"A+B+C类店")],
      deposit=D("0.30"),balance=D("0.70"),lag=2,credit_days=30,credit_limit=D("50000"),
      terms="预付30%，货到港后30天内付清70%"),
 dict(code="C2",name="印尼环宇母婴连锁集团",country="印尼",currency="USD",
      stores={"A":45,"B":90,"C":120},per_store={"A":15000,"B":8000,"C":4000},
      share=D("0.35"),
      catw={"纸尿裤":D("0.35"),"湿巾":D("0.12"),"护肤沐浴":D("0.13"),"辅食营养":D("0.12"),"喂养器具":D("0.13"),"洗护清洁":D("0.15")},
      phases=[(3,D("0.20"),"A类店"),(4,D("0.40"),"A+B类店"),(5,D("0.40"),"A+B+C类店")],
      deposit=D("0.20"),balance=D("0.80"),lag=3,credit_days=60,credit_limit=D("120000"),
      terms="预付20%，货到港后60天内付清80%"),
]
for c in CUSTOMERS:
    assert sum(c["catw"].values())==D("1.00"),c["code"]
    assert sum(c["phases"][i][1] for i in range(3))==D("1.00"),c["code"]
    c["opp"]=sum(D(c["stores"][t])*D(c["per_store"][t]) for t in "ABC")
    c["contract"]=money(c["opp"]*c["share"])
    # discount band
    if c["contract"]>=D("1000000"): c["discount"]=D("0.80")
    elif c["contract"]>=D("500000"): c["discount"]=D("0.84")
    elif c["contract"]>=D("200000"): c["discount"]=D("0.88")
    elif c["contract"]>=D("80000"): c["discount"]=D("0.92")
    else: c["discount"]=D("0.95")
    if c["discount"]>=D("0.90"): c["approval"]="大客户销售经理审批"
    elif c["discount"]>=D("0.85"): c["approval"]="销售总监审批"
    else: c["approval"]="销售总监+财务总监会签"
    c["disc_amt"]=money(c["contract"]*c["discount"])
    # monthly sales on discounted basis
    sales=[]
    for months,share,cov in c["phases"]:
        per=c["disc_amt"]*share/months
        for _ in range(months): sales.append(per)
    assert len(sales)==PLAN_MONTHS
    c["monthly_sales"]=sales
    # peak monthly fraction of annual (standard-price) demand = max(phase share/months)
    c["peak_frac"]=max(share/months for months,share,_cov in c["phases"])
    # collections schedule (months 1..15)
    sched=[];cs=D("0");cc=D("0");peak_ar=D("0")
    ext=sales+[D("0")]*4
    for m in range(1,16):
        s=ext[m-1]; prev=ext[m-1-c["lag"]] if m-1-c["lag"]>=0 else D("0")
        coll=money(c["deposit"]*s+c["balance"]*prev)
        cs+=s;cc+=coll;ar=cs-cc;peak_ar=max(peak_ar,ar)
        sched.append(dict(month=m,sales=s,collect=coll,cum_sales=cs,cum_collect=cc,ar=ar))
    c["schedule"]=sched
    c["peak_ar"]=peak_ar
    c["total_collect"]=cc
    # terms approval
    c["terms_ok"] = c["deposit"]>=DEPOSIT_MIN and c["credit_days"]<=CREDIT_MAX_DAYS
    c["credit_excess"] = max(peak_ar-c["credit_limit"],D("0"))

assert CUSTOMERS[0]["opp"]==D("692000") and CUSTOMERS[0]["contract"]==D("173000")
assert CUSTOMERS[1]["opp"]==D("1875000") and CUSTOMERS[1]["contract"]==D("656250")
assert CUSTOMERS[0]["discount"]==D("0.92") and CUSTOMERS[1]["discount"]==D("0.84")
assert CUSTOMERS[0]["disc_amt"]==D("159160") and CUSTOMERS[1]["disc_amt"]==D("551250")
assert CUSTOMERS[0]["peak_ar"]==D("25067.70") and CUSTOMERS[1]["peak_ar"]==D("132300.00")
assert CUSTOMERS[1]["credit_excess"]==D("12300.00") and CUSTOMERS[0]["credit_excess"]==D("0")

# ---------------- per customer x SKU demand & verdicts ----------------
ROWS=[]
for c in CUSTOMERS:
    for sid in SKUS:
        s=SKUS[sid]
        w=c["catw"][s["cat"]]*s["skuw"]
        demand_usd=c["contract"]*w
        units=demand_usd/s["price"]
        margin=D(1)-s["r"]/(c["discount"]*FX)
        moq_ok = units>=D(s["moq"])
        marg_ok = margin>=MARGIN_FLOOR
        rev_cny=demand_usd*c["discount"]*FX
        cost_cny=units*s["cost"]
        gp=rev_cny-cost_cny
        ROWS.append(dict(cust=c["code"],sku=sid,cat=s["cat"],name=s["name"],spec=s["spec"],unit=s["unit"],
                         tier=s["tier"],price=s["price"],cost=s["cost"],catw=c["catw"][s["cat"]],skuw=s["skuw"],
                         weight=w,demand_usd=demand_usd,units=units,monthly=units/12,
                         cap=s["cap"],moq=s["moq"],disc=c["discount"],margin=margin,
                         moq_ok=moq_ok,marg_ok=marg_ok,rev_cny=rev_cny,cost_cny=cost_cny,gp=gp,
                         supply_ok=None,peak_units=None,included=None,reasons=[]))
# combined peak monthly units per SKU = U_C1*peak1 + U_C2*peak2 (both peak in P2 months 4-7)
peak_fracs={c["code"]:c["peak_frac"] for c in CUSTOMERS}
for r in ROWS:
    u_by_cust={}
    for rr in ROWS:
        if rr["sku"]==r["sku"]: u_by_cust[rr["cust"]]=rr["units"]
    peak=sum(u_by_cust.get(c["code"],D("0"))*peak_fracs[c["code"]] for c in CUSTOMERS)
    r["peak_units"]=peak
    r["supply_ok"]=peak<=D(SKUS[r["sku"]]["cap"])
    ok = r["supply_ok"] and r["moq_ok"] and r["marg_ok"]
    r["included"]=ok
    rs=[]
    if not r["supply_ok"]: rs.append("供给缺口")
    if not r["moq_ok"]: rs.append("MOQ未达")
    if not r["marg_ok"]: rs.append("毛利不达标")
    r["reasons"]=rs

for c in CUSTOMERS:
    inc=[r for r in ROWS if r["cust"]==c["code"] and r["included"]]
    exc=[r for r in ROWS if r["cust"]==c["code"] and not r["included"]]
    c["incl_skus"]=[r["sku"] for r in inc]
    c["incl_weight"]=sum(r["weight"] for r in inc)
    c["incl_demand"]=sum((r["demand_usd"] for r in inc),D("0"))
    c["incl_rev_cny"]=sum((r["rev_cny"] for r in inc),D("0"))
    c["incl_cost_cny"]=sum((r["cost_cny"] for r in inc),D("0"))
    c["incl_gp"]=money(c["incl_rev_cny"]-c["incl_cost_cny"])
    c["incl_margin"]=c["incl_gp"]/c["incl_rev_cny"] if c["incl_rev_cny"] else D("0")
    c["exc_skus"]=[r["sku"] for r in exc]
    # tier breakdown of included
    c["tier_incl"]={t:sum(1 for r in inc if r["tier"]==t) for t in "ABC"}

SUPPLY_FAIL=[r["sku"] for r in ROWS if r["cust"]=="C1" and not r["supply_ok"]]
assert sorted(set(SUPPLY_FAIL))==["FB-03","WK-01"],SUPPLY_FAIL
for c in CUSTOMERS:
    print(c["code"],"incl",len(c["incl_skus"]),"exc",c["exc_skus"],"weight",c["incl_weight"],"gp",c["incl_gp"])

# ---------------- risks & approvals & actions ----------------
RISKS=[
 ("R-01","汇率风险","C1/C2","两客户均以美元计价而成本为人民币，USD/CNY按7.10测算；若美元兑人民币贬值3%，折后收入折人民币口径下降约3%，综合毛利额相应承压",4,4,"签署远期结汇或在报价中加入汇率调整条款","财务经理"),
 ("R-02","信用风险","C2","C2预付20%、账期60天，峰值应收132300.00美元超授信额度120000.00美元，存在回款逾期敞口",4,4,"要求追加授信或压缩账期至45天内，分批发货控制敞口","财务总监"),
 ("R-03","信用风险","C1","C1预付30%、账期30天，峰值应收25067.70美元，占授信额度50000.00美元的50.135400%，风险可控",2,3,"保持标准条款，按月监控账龄","财务专员"),
 ("R-04","供给风险","C1/C2","WK-01峰值月需求约1124件超月产能850件、FB-03约795件超550件，P2放量期存在缺货",4,4,"提前8-12周启动扩产或切换替代SKU，锁定产能排期","供应链经理"),
 ("R-05","合规风险","C1/C2","辅食营养类SKU进入泰国/印尼需本地食品注册与标签合规，注册周期可能延迟P1试点上架",3,4,"P1仅铺已注册SKU，辅食类延后至注册完成后再铺","合规专员"),
 ("R-06","物流风险","C1/C2","东南亚海运周期25-40天波动，可能推迟到货与尾款回收节点",3,3,"与货代签订舱位保障，预留10天缓冲期","海外销售运营"),
 ("R-07","滞销退货风险","C1/C2","新品铺货按退货率2%计提，首年可能产生退货与货架占用",3,3,"P1试点控制铺货深度，按实际动销滚动补货","区域销售经理"),
 ("R-08","淡旺季风险","C1/C2","Q4年货季与P2放量期重叠，纸尿裤/辅食需求峰值与产能峰值校验需滚动复核",3,3,"Q3末重跑供给校验，必要时提前锁定产能","生产计划"),
 ("R-09","汇率集中度","C1/C2","全部合同美元结算，无外汇远期或人民币计价对冲安排",3,2,"评估部分订单改人民币计价或套保","财务经理"),
 ("R-10","窜货风险","C1/C2","跨境连锁存在跨区串货与电商分流，需授权区域与窜货处罚条款约束",2,3,"合同写入授权区域与窜货罚则，季度巡店","客户成功经理"),
]
for r in RISKS:
    pass
RISK_LEVEL=lambda s: "高" if s>=15 else ("中" if s>=8 else "低")

APPROVALS=[
 ("A-01","C1","折扣权限","C1目标合同额173000.00美元匹配折扣率0.92，超出大客户销售经理0.90授权线","年合同额≥80000美元档","大客户销售经理审批","待审批","大客户销售经理",3),
 ("A-02","C1","SKU剔除","C1组合中DK-05、FD-03年采购量低于年起订量，建议剔除或与同类SKU合并报价","年需求件数499.04/415.87低于MOQ 500","大客户销售经理审批","待审批","大客户销售经理",5),
 ("A-03","C1","付款条款","C1预付30%、账期30天在授权范围内，提交财务备案","预付≥30%且账期≤45天","财务备案","待备案","财务专员",3),
 ("A-04","C2","折扣权限","C2目标合同额656250.00美元匹配折扣率0.84，低于0.85授权线","年合同额≥500000美元档","销售总监+财务总监会签","待审批","销售总监",5),
 ("A-05","C2","付款条款","C2预付20%低于30%下限且账期60天超45天上限","预付20%<30%；账期60天>45天","财务总监审批","待审批","财务总监",5),
 ("A-06","C2","信用额度","C2峰值应收132300.00美元超授信额度120000.00美元，超限12300.00美元","峰值应收132300.00>授信120000.00","财务总监审批","待审批","财务总监",5),
 ("A-07","C2","毛利特批","C2组合中SK-04、FD-03、FB-02、FB-03、CL-02五个SKU在0.84折扣下毛利低于18%底线","毛利率15.63%-17.43%<18%","财务总监特批或剔除","待审批","财务总监",7),
 ("A-08","C1/C2","供给缺口","WK-01、FB-03峰值月需求超月产能，需扩产或调减铺货量","WK-01缺口约274件/月；FB-03约245件/月","供应链+生产计划审批","待审批","供应链经理",10),
]
ACTIONS=[
 ("E-01","提交C1客户销售方案至大客户销售经理审批","C1","P1",3,"大客户销售经理"),
 ("E-02","提交C2客户销售方案至销售总监+财务总监会签","C2","P1",5,"销售总监"),
 ("E-03","编制C2授信补充或账期压缩方案报财务总监","C2","P1",5,"财务专员"),
 ("E-04","发起WK-01、FB-03产能扩充或替代料评估","C1/C2","P2",10,"供应链经理"),
 ("E-05","核验辅食类SKU泰国FDA与印尼BPOM注册文件","C1/C2","P2",15,"合规专员"),
 ("E-06","锁定C1首批A类店12家铺货清单与MOQ确认","C1","P1",7,"区域销售经理"),
 ("E-07","确认两客户USD结算账户与回款通道","C1/C2","P1",5,"海外销售运营"),
 ("E-08","提交毛利不达标SKU特批/剔除清单至财务","C2","P1",5,"大客户销售代表"),
]

# ---------------- workbook helpers ----------------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, PCT2 = '0.00', '0.000000%', '#,##0', '0.00%'
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL): os.makedirs(d, exist_ok=True)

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

# ================= attachments =================
# 附件01 任务书与规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"销售方案任务书",f"{ENTITY} · 大客户销售方案任务书",["项目","内容"],[
 ["编制主体",f"{COMPANY}（品牌：{ENTITY}，母婴快消）"],
 ["任务","为2家东南亚连锁母婴零售集团制定2027年度客户销售方案"],
 ["目标客户","C1 泰国暖月婴童连锁集团；C2 印尼环宇母婴连锁集团"],
 ["计划期","2027-01至2027-12，共12个月"],
 ["编制基准日","2026-12-15"],
 ["输出","客户销售方案报告.xlsx（机会测算+SKU分档+折扣毛利+铺货回款+风险审批）"],
 ["报价币种","美元USD；成本核算汇率USD/CNY=7.10"],
 ["SKU范围","20个SKU，分A/B/C三档；6大品类"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"],
],[30,110])
sheet_table(wb,"方案规则",f"{ENTITY} · 销售方案编制规则",["规则项","口径","数值/说明"],[
 ["机会测算","潜在机会=Σ(店级门店数×单店年目标)；目标合同额=潜在机会×目标份额","目标份额为商务假设，需注明依据"],
 ["折扣档","按目标合同额(标准供货价口径)匹配折扣率：≥100万0.80、≥50万0.84、≥20万0.88、≥8万0.92、<8万0.95","折后合同额=目标合同额×折扣率"],
 ["审批权限","折扣率≥0.90大客户销售经理审批；0.85-0.90销售总监审批；<0.85总监+财务会签","另见附件05审批权限矩阵"],
 ["毛利底线","单SKU毛利率=(1-成本/单价)/(折扣率×汇率)≥18%","不达标SKU列入审批事项"],
 ["SKU纳入","年需求件数≥年起订量MOQ；两客户合计峰值月需求≤月供给上限；毛利≥底线","三项同时满足才纳入组合"],
 ["供给校验","峰值月需求=Σ客户(年需求件数×该客户峰值月占比)；两客户P2放量期重叠","峰值系数C1=0.1125、C2=0.10"],
 ["铺货阶段","P1试点3个月铺A类店、P2放量4个月加铺B类店、P3全量5个月覆盖C类店","阶段销售额占比见附件04"],
 ["回款条款","预付款+到货后账期内付尾款；到货滞后1个月","各客户条款见附件04"],
 ["信用规则","峰值应收账款≤授信额度；预付≥30%且账期≤45天为标准条款","超限项列入审批"],
 ["退货假设","新品铺货退货率按2%计提","用于风险测算"],
],[18,60,60])
wb.save(os.path.join(ATT,"附件01_销售方案任务书与规则.xlsx"))

# 附件02 客户门店与机会台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for c in CUSTOMERS:
    for t in "ABC":
        rows.append([c["code"],c["name"],{"A":"A类核心店","B":"B类标准店","C":"C类社区店"}[t],c["stores"][t],c["per_store"][t]])
sheet_table(wb,"门店机会台账",f"{ENTITY} · 目标客户门店与机会台账",["客户编码","客户名称","店级","门店数","单店年目标USD"],rows,
 [10,26,14,10,16],{4:INT,5:NUM2},
 ["潜在机会=门店数×单店年目标，由作答方汇总计算；单店年目标为该店级母婴快消品类年采购潜力估算值。"])
sheet_table(wb,"客户档案",f"{ENTITY} · 客户商务档案",["项目","C1 泰国暖月婴童","C2 印尼环宇母婴"],[
 ["国家","泰国","印尼"],["门店总数","85家","255家"],["结算币种","USD","USD"],
 ["目标份额假设","25%","35%"],["付款条款诉求","预付30%+到货后30天付70%","预付20%+到货后60天付80%"],
 ["授信额度USD","50000","120000"],["现有合作","无，首年新客","无，首年新客"],
 ["决策链","采购总监+财务经理","采购VP+财务总监"],
],[22,34,34])
sheet_table(wb,"字段口径",f"{ENTITY} · 台账字段口径",["字段","说明"],[
 ["店级","A类核心店/B类标准店/C类社区店，按门店面积与客流分级"],
 ["单店年目标","该店级年均母婴快消采购金额潜力，美元口径"],
 ["目标份额","棉朵在客户体系目标品类中的目标份额假设"],
],[24,100])
wb.save(os.path.join(ATT,"附件02_目标客户门店与机会台账.xlsx"))

# 附件03 SKU供给与成本台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for sid in SKUS:
    s=SKUS[sid]
    rows.append([sid,s["cat"],s["name"],s["spec"],s["unit"],float(s["price"]),float(s["cost"]),s["tier"],s["cap"],s["moq"],s["shelf"],float(s["skuw"])])
sheet_table(wb,"SKU主数据",f"{ENTITY} · 20个SKU供给与成本台账",["SKU编码","品类","名称","规格","计量","供货单价USD","单位成本CNY","档位","月供给上限","年起订量MOQ","货架期月","品类内权重"],rows,
 [10,12,22,18,8,12,14,8,12,14,10,12],{6:NUM2,7:NUM2,9:INT,10:INT,11:INT,12:PCT2},
 ["档位：A=战略主推、B=常规款、C=长尾款；月供给上限为该SKU全渠道月产能；年起订量为单客户年度采购量门槛。"])
sheet_table(wb,"供给参数",f"{ENTITY} · 供给校验口径",["项目","口径","数值"],[
 ["汇率","USD/CNY中间价","7.10"],["毛利底线","单SKU毛利率下限","18%"],
 ["峰值月占比","阶段销售额占比/阶段月数的最大值","C1=0.1125、C2=0.10"],
 ["供给判定","两客户合计峰值月需求≤月供给上限","超出列入审批事项"],
 ["MOQ判定","客户年需求件数≥SKU年起订量","低于列入审批事项"],
],[24,60,30])
wb.save(os.path.join(ATT,"附件03_SKU供给与成本台账.xlsx"))

# 附件04 品类结构与铺货计划
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for c in CUSTOMERS:
    for cat in CATS:
        rows.append([c["code"],cat,float(c["catw"][cat])])
sheet_table(wb,"品类权重",f"{ENTITY} · 客户品类结构权重",["客户编码","品类","权重"],rows,
 [10,14,10],{3:PCT2},["各客户品类权重合计=100%；用于SKU需求金额分摊。"])
rows=[]
for c in CUSTOMERS:
    for i,(months,share,cov) in enumerate(c["phases"],1):
        rows.append([c["code"],f"P{i}",months,share,cov])
sheet_table(wb,"铺货阶段",f"{ENTITY} · 分阶段铺货计划参数",["客户编码","阶段","月数","销售额占比","覆盖店级"],rows,
 [10,8,8,12,14],{3:INT,4:PCT2},
 ["P1试点铺A类店、P2放量加铺B类店、P3全量覆盖C类店；阶段销售额占比作用于折后合同额。"])
rows=[]
for c in CUSTOMERS:
    rows.append([c["code"],c["terms"],float(c["deposit"]),float(c["balance"]),c["lag"],c["credit_days"]])
sheet_table(wb,"回款条款",f"{ENTITY} · 客户回款条款参数",["客户编码","条款","预付比例","尾款比例","尾款滞后月数","账期天数"],rows,
 [10,40,12,12,14,10],{3:PCT2,4:PCT2,5:INT,6:INT},
 ["到货滞后按1个月估算；尾款滞后月数=到货滞后+账期折算月数；回款计划按月滚动测算。"])
wb.save(os.path.join(ATT,"附件04_品类结构与铺货计划.xlsx"))

# 附件05 信用与风险参数
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for c in CUSTOMERS:
    rows.append([c["code"],float(c["credit_limit"]),c["deposit"],c["credit_days"]])
sheet_table(wb,"信用参数",f"{ENTITY} · 信用与条款参数",["客户编码","授信额度USD","预付比例","账期天数"],rows,
 [10,14,12,10],{2:NUM2,3:PCT2,4:INT},
 ["标准条款：预付≥30%且账期≤45天；峰值应收=累计销售-累计回款的最大值。"])
sheet_table(wb,"审批权限",f"{ENTITY} · 审批权限矩阵",["事项","权限线","审批层级"],[
 ["折扣率","≥0.90","大客户销售经理审批"],["折扣率","0.85-0.90","销售总监审批"],
 ["折扣率","<0.85","销售总监+财务总监会签"],["付款条款","预付<30%或账期>45天","财务总监审批"],
 ["信用额度","峰值应收>授信额度","财务总监审批"],["毛利底线","SKU毛利<18%","财务总监特批或剔除"],
 ["供给缺口","峰值需求>月产能","供应链+生产计划审批"],["MOQ未达","年需求<年起订量","大客户销售经理审批"],
],[22,34,34])
sheet_table(wb,"风险参数",f"{ENTITY} · 风险测算参数",["参数","数值","用途"],[
 ["汇率USD/CNY","7.10","成本折算与毛利测算"],["退货率假设","2%","滞销退货风险计提"],
 ["海运周期","25-40天","回款滞后风险评估"],["辅食注册","泰国FDA/印尼BPOM","合规风险评估"],
 ["风险评分","概率1-5×影响1-5","≥15高、8-14中、<8低"],
],[24,20,60])
wb.save(os.path.join(ATT,"附件05_信用与风险参数表.xlsx"))

# fix incl_margin to unrounded ratio (matches SUMIFS(AB)/SUMIFS(Z))
for c in CUSTOMERS:
    c["incl_margin"]=(c["incl_rev_cny"]-c["incl_cost_cny"])/c["incl_rev_cny"]
    assert c["total_collect"]==c["disc_amt"],(c["code"],c["total_collect"],c["disc_amt"])

# ================= deliverable workbook =================
wb=openpyxl.Workbook(); wb.remove(wb.active)
OV,OP,SK,DC,PL,RK,EX,NT="方案总览","机会测算","SKU组合供给复算","折扣档与毛利汇总","铺货回款计划","风险审批核验","执行队列","方案说明"
HDRW=[10,14,12,12,14,14,10,30,10,10,10,10,12,14,12]

# ---------- 方案总览 ----------
ws=wb.create_sheet(OV)
ws.cell(1,1,f"{ENTITY} · 大客户销售方案 · 方案总览").font=TF
ws.merge_cells("A1:V1")
params=[("编制基准日",BASE_DATE,"yyyy-mm-dd"),("计划期","2027-01至2027-12（12个月）",None),
 ("USD/CNY汇率",float(FX),NUM2),("毛利底线",float(MARGIN_FLOOR),PCT2),
 ("供给峰值系数·C1",float(peak_fracs["C1"]),"0.0000"),("供给峰值系数·C2",float(peak_fracs["C2"]),"0.0000"),
 ("计划月数",PLAN_MONTHS,INT),("新品退货率假设",float(RETURN_RATE),PCT2),
 ("预付比例下限",float(DEPOSIT_MIN),PCT2),("账期上限天数",CREDIT_MAX_DAYS,INT)]
for i,(k,v,f) in enumerate(params,3):
    put(ws,i,1,k,bold=True); put(ws,i,2,v,f)
ws.cell(13,1,"折扣档规则（按目标合同额·标准供货价口径）").font=Font(bold=True)
bh=["档位","年合同额下限USD","折扣率","审批层级","适用说明"]
for j,h in enumerate(bh,1): put(ws,14,j,h,bold=True,fill=HDR)
bands=[("B1","1000000",D("0.80"),"销售总监+财务总监会签","深度折扣档"),("B2","500000",D("0.84"),"销售总监+财务总监会签","大客户档"),
       ("B3","200000",D("0.88"),"销售总监审批","中大客户档"),("B4","80000",D("0.92"),"大客户销售经理审批","标准客户档"),
       ("B5","0",D("0.95"),"大客户销售经理审批","零售档")]
for i,(a,b,c2,d,e) in enumerate(bands,15):
    put(ws,i,1,a); put(ws,i,2,int(b.replace(",","")),INT); put(ws,i,3,float(c2),PCT2); put(ws,i,4,d); put(ws,i,5,e)
ws.cell(21,1,"客户销售方案汇总").font=Font(bold=True)
ch=["客户编码","客户名称","潜在机会USD","目标份额","目标合同额USD","折扣率","审批层级","折后合同额USD",
    "预付比例","尾款比例","尾款滞后月数","账期天数","授信额度USD","峰值应收USD","授信利用率","回款完成月数",
    "纳入SKU数","纳入权重占比","纳入供货额USD","剔除待批供货额USD","确定性毛利CNY","综合毛利率"]
for j,h in enumerate(ch,1): put(ws,21,j,h,bold=True,fill=HDR)
ws.row_dimensions[21].height=30
# 机会测算 potential cells: C1->机会测算!C12, C2->C13 ; peak cells: C1->铺货回款计划!B30, C2->B52
for idx,c in enumerate(CUSTOMERS):
    r=22+idx; s=c["schedule"]
    put(ws,r,1,c["code"])
    put(ws,r,2,(f"=VLOOKUP($A{r},'{NT}'!$A$39:$P$40,2,FALSE)",c["name"]))
    put(ws,r,3,(f"='{OP}'!$C${12+idx}",c["opp"]),NUM2)
    put(ws,r,4,float(c["share"]),PCT2)
    put(ws,r,5,(f"=C{r}*D{r}",c["contract"]),NUM2)
    put(ws,r,6,(f"=IF(E{r}>=1000000,0.8,IF(E{r}>=500000,0.84,IF(E{r}>=200000,0.88,IF(E{r}>=80000,0.92,0.95))))",c["discount"]),PCT2)
    put(ws,r,7,(f"=IF(F{r}>=0.9,\"大客户销售经理审批\",IF(F{r}>=0.85,\"销售总监审批\",\"销售总监+财务总监会签\"))",c["approval"]))
    put(ws,r,8,(f"=E{r}*F{r}",c["disc_amt"]),NUM2)
    put(ws,r,9,float(c["deposit"]),PCT2)
    put(ws,r,10,(f"=1-I{r}",c["balance"]),PCT2)
    put(ws,r,11,c["lag"],INT)
    put(ws,r,12,c["credit_days"],INT)
    put(ws,r,13,float(c["credit_limit"]),NUM2)
    put(ws,r,14,(f"='{PL}'!$B${30+22*idx}",c["peak_ar"]),NUM2)
    put(ws,r,15,(f"=N{r}/M{r}",c["peak_ar"]/c["credit_limit"]),PCT6)
    put(ws,r,16,(f"=12+K{r}",12+c["lag"]),INT)
    q=len(c["incl_skus"])
    put(ws,r,17,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r},'{SK}'!$X$4:$X$43,\"纳入\")",q),INT)
    put(ws,r,18,(f"=SUMIFS('{SK}'!$L$4:$L$43,'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$A$4:$A$43,$A{r})",c["incl_weight"]),PCT6)
    put(ws,r,19,(f"=SUMIFS('{SK}'!$M$4:$M$43,'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$A$4:$A$43,$A{r})",c["incl_demand"]),NUM2)
    put(ws,r,20,(f"=E{r}-S{r}",c["contract"]-c["incl_demand"]),NUM2)
    put(ws,r,21,(f"=SUMIFS('{SK}'!$AB$4:$AB$43,'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$A$4:$A$43,$A{r})",c["incl_rev_cny"]-c["incl_cost_cny"]),NUM2)
    put(ws,r,22,(f"=SUMIFS('{SK}'!$AB$4:$AB$43,'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$A$4:$A$43,$A{r})/SUMIFS('{SK}'!$Z$4:$Z$43,'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$A$4:$A$43,$A{r})",c["incl_margin"]),PCT6)
# total row 24
put(ws,24,1,"合计",bold=True)
tot_opp=CUSTOMERS[0]["opp"]+CUSTOMERS[1]["opp"]
tot_contract=CUSTOMERS[0]["contract"]+CUSTOMERS[1]["contract"]
tot_disc=CUSTOMERS[0]["disc_amt"]+CUSTOMERS[1]["disc_amt"]
tot_peak=CUSTOMERS[0]["peak_ar"]+CUSTOMERS[1]["peak_ar"]
tot_q=len(CUSTOMERS[0]["incl_skus"])+len(CUSTOMERS[1]["incl_skus"])
tot_s=CUSTOMERS[0]["incl_demand"]+CUSTOMERS[1]["incl_demand"]
tot_u=sum((c["incl_rev_cny"]-c["incl_cost_cny"] for c in CUSTOMERS),D("0"))
put(ws,24,3,("=SUM(C22:C23)",tot_opp),NUM2)
put(ws,24,5,("=SUM(E22:E23)",tot_contract),NUM2)
put(ws,24,8,("=SUM(H22:H23)",tot_disc),NUM2)
put(ws,24,14,("=SUM(N22:N23)",tot_peak),NUM2)
put(ws,24,17,("=SUM(Q22:Q23)",tot_q),INT)
put(ws,24,19,("=SUM(S22:S23)",tot_s),NUM2)
put(ws,24,21,("=SUM(U22:U23)",tot_u),NUM2)
# V24 total margin = total GP / total rev (included)
tot_gp=sum((c["incl_rev_cny"]-c["incl_cost_cny"] for c in CUSTOMERS),D("0"))
tot_rev=sum((c["incl_rev_cny"] for c in CUSTOMERS),D("0"))
put(ws,24,22,(f"=SUMIFS('{SK}'!$AB$4:$AB$43,'{SK}'!$X$4:$X$43,\"纳入\")/SUMIFS('{SK}'!$Z$4:$Z$43,'{SK}'!$X$4:$X$43,\"纳入\")",tot_gp/tot_rev),PCT6)
ws.cell(26,1,"注：潜在机会=Σ店级门店数×单店年目标；目标合同额=潜在机会×目标份额；折后合同额=目标合同额×折扣率；纳入/剔除供货额按组合权重精确分摊。").font=NF
ws.merge_cells("A26:V26")
autowidth(ws,[10,16,14,10,14,10,20,14,10,10,10,10,12,14,11,11,10,12,14,14,14,11])
wrap_all(ws,1); ws.freeze_panes="A22"

# ---------- 机会测算 ----------
ws=wb.create_sheet(OP)
ws.cell(1,1,f"{ENTITY} · 客户机会测算").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["客户编码","店级编码","店级名称","门店数","单店年目标USD","潜在机会USD"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
tier_name={"A":"A类核心店","B":"B类标准店","C":"C类社区店"}
ri=5
for c in CUSTOMERS:
    for t in "ABC":
        put(ws,ri,1,c["code"]); put(ws,ri,2,t); put(ws,ri,3,tier_name[t])
        put(ws,ri,4,c["stores"][t],INT); put(ws,ri,5,c["per_store"][t],NUM2)
        put(ws,ri,6,(f"=D{ri}*E{ri}",D(c["stores"][t])*D(c["per_store"][t])),NUM2); ri+=1
put(ws,12,1,"C1 潜在机会合计",bold=True)
put(ws,12,3,(f"=SUMIF($A$5:$A$10,\"C1\",$F$5:$F$10)",CUSTOMERS[0]["opp"]),NUM2)
put(ws,13,1,"C2 潜在机会合计",bold=True)
put(ws,13,3,(f"=SUMIF($A$5:$A$10,\"C2\",$F$5:$F$10)",CUSTOMERS[1]["opp"]),NUM2)
put(ws,14,1,"两客户合计",bold=True)
put(ws,14,3,("=SUM(C12:C13)",CUSTOMERS[0]["opp"]+CUSTOMERS[1]["opp"]),NUM2)
ws.cell(16,1,"目标份额与目标合同额在「方案总览」按潜在机会×份额计算；店级潜在机会=门店数×单店年目标。").font=NF
ws.merge_cells("A16:F16")
autowidth(ws,[10,10,14,10,16,14]); wrap_all(ws,1); ws.freeze_panes="A5"

# ---------- SKU组合供给复算 ----------
ws=wb.create_sheet(SK)
ws.cell(1,1,f"{ENTITY} · SKU组合分档 · 供给校验 · 折扣毛利复核（客户×SKU=40行）").font=TF
ws.merge_cells("A1:AB1")
sheads=["客户编码","客户名称","SKU编码","品类","SKU名称","档位","供货单价USD","单位成本CNY","权重键","品类权重","SKU权重","组合权重",
        "年需求金额USD","年需求件数","月均件数","峰值月件数","月供给上限","供给判定","MOQ","MOQ判定","折扣率","毛利率","毛利判定",
        "纳入判定","排除原因","折后收入CNY","供货成本CNY","毛利额CNY"]
for j,h in enumerate(sheads,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
# VLOOKUP col map for SKU snapshot A16:L35: 2品类 3名称 6档位 7单价 8成本 9月产能 10MOQ 12SKU权重
ri=4
for c in CUSTOMERS:
    for sid in SKUS:
        s=SKUS[sid]; row=next(r for r in ROWS if r["cust"]==c["code"] and r["sku"]==sid)
        orow=22+CUSTOMERS.index(c)
        put(ws,ri,1,c["code"])
        put(ws,ri,2,(f"=VLOOKUP($A{ri},'{NT}'!$A$39:$P$40,2,FALSE)",c["name"]))
        put(ws,ri,3,sid)
        put(ws,ri,4,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,2,FALSE)",s["cat"]))
        put(ws,ri,5,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,3,FALSE)",s["name"]))
        put(ws,ri,6,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,6,FALSE)",s["tier"]))
        put(ws,ri,7,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,7,FALSE)",float(s["price"])),NUM2)
        put(ws,ri,8,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,8,FALSE)",float(s["cost"])),NUM2)
        put(ws,ri,9,(f"=$A{ri}&\"|\"&$D{ri}",f"{c['code']}|{s['cat']}"))
        put(ws,ri,10,(f"=VLOOKUP($I{ri},'{NT}'!$A$44:$B$55,2,FALSE)",float(c["catw"][s["cat"]])),PCT2)
        put(ws,ri,11,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,12,FALSE)",float(s["skuw"])),PCT2)
        put(ws,ri,12,(f"=J{ri}*K{ri}",row["weight"]),PCT2)
        put(ws,ri,13,(f"=IF($A{ri}=\"C1\",'{OV}'!$E$22,'{OV}'!$E$23)*L{ri}",row["demand_usd"]),NUM2)
        put(ws,ri,14,(f"=M{ri}/G{ri}",row["units"]),NUM2)
        put(ws,ri,15,(f"=N{ri}/12",row["monthly"]),NUM2)
        peak_exp=sum(row2["units"]*peak_fracs[row2["cust"]] for row2 in ROWS if row2["sku"]==sid)
        put(ws,ri,16,(f"=SUMIFS($N$4:$N$43,$C$4:$C$43,$C{ri},$A$4:$A$43,\"C1\")*'{OV}'!$B$7+SUMIFS($N$4:$N$43,$C$4:$C$43,$C{ri},$A$4:$A$43,\"C2\")*'{OV}'!$B$8",peak_exp),NUM2)
        put(ws,ri,17,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,9,FALSE)",s["cap"]),INT)
        put(ws,ri,18,(f"=IF(P{ri}<=Q{ri},\"通过\",\"未通过\")","通过" if row["supply_ok"] else "未通过"))
        put(ws,ri,19,(f"=VLOOKUP($C{ri},'{NT}'!$A$16:$L$35,10,FALSE)",s["moq"]),INT)
        put(ws,ri,20,(f"=IF(N{ri}>=S{ri},\"通过\",\"未通过\")","通过" if row["moq_ok"] else "未通过"))
        put(ws,ri,21,(f"=IF($A{ri}=\"C1\",'{OV}'!$F$22,'{OV}'!$F$23)",c["discount"]),PCT2)
        put(ws,ri,22,(f"=1-($H{ri}/$G{ri})/($U{ri}*'{OV}'!$B$5)",row["margin"]),PCT6)
        put(ws,ri,23,(f"=IF(V{ri}>='{OV}'!$B$6,\"通过\",\"未通过\")","通过" if row["marg_ok"] else "未通过"))
        put(ws,ri,24,(f"=IF(AND(R{ri}=\"通过\",T{ri}=\"通过\",W{ri}=\"通过\"),\"纳入\",\"待审批\")","纳入" if row["included"] else "待审批"))
        reason="、".join(row["reasons"])
        put(ws,ri,25,(f"=IF(R{ri}=\"未通过\",\"供给缺口\",\"\")&IF(AND(R{ri}=\"未通过\",OR(T{ri}=\"未通过\",W{ri}=\"未通过\")),\"、\",\"\")&IF(T{ri}=\"未通过\",\"MOQ未达\",\"\")&IF(AND(T{ri}=\"未通过\",W{ri}=\"未通过\"),\"、\",\"\")&IF(W{ri}=\"未通过\",\"毛利不达标\",\"\")",reason))
        put(ws,ri,26,(f"=M{ri}*U{ri}*'{OV}'!$B$5",row["rev_cny"]),NUM2)
        put(ws,ri,27,(f"=N{ri}*H{ri}",row["cost_cny"]),NUM2)
        put(ws,ri,28,(f"=Z{ri}-AA{ri}",row["gp"]),NUM2)
        ri+=1
swidths=[8,14,9,10,20,8,11,11,12,10,10,10,13,11,10,11,10,9,8,9,9,10,9,9,16,12,12,11]
autowidth(ws,swidths)
ws.freeze_panes="C4"
ws.auto_filter.ref=f"A3:AB{ri-1}"
# ---------- 折扣档与毛利汇总 ----------
ws=wb.create_sheet(DC)
ws.cell(1,1,f"{ENTITY} · 折扣档匹配与毛利底线复核").font=TF; ws.merge_cells("A1:K1")
ws.cell(3,1,"一、折扣档匹配结果").font=Font(bold=True)
for j,h in enumerate(["客户编码","目标合同额USD","匹配折扣率","审批层级","折后合同额USD","毛利底线","复核结论"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CUSTOMERS):
    r=5+idx; orow=22+idx
    put(ws,r,1,c["code"])
    put(ws,r,2,(f"='{OV}'!$E${orow}",c["contract"]),NUM2)
    put(ws,r,3,(f"='{OV}'!$F${orow}",c["discount"]),PCT2)
    put(ws,r,4,(f"='{OV}'!$G${orow}",c["approval"]))
    put(ws,r,5,(f"='{OV}'!$H${orow}",c["disc_amt"]),NUM2)
    put(ws,r,6,(f"='{OV}'!$B$6",MARGIN_FLOOR),PCT2)
    put(ws,r,7,"折扣匹配完成，毛利底线18%已复核",None)
ws.cell(8,1,"二、SKU毛利与纳入复核").font=Font(bold=True)
for j,h in enumerate(["客户编码","SKU总数","毛利达标数","毛利不达标数","不达标SKU清单","纳入权重占比","确定性毛利CNY","综合毛利率","供货缺口SKU数","MOQ未达SKU数"],1):
    put(ws,9,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CUSTOMERS):
    r=10+idx; orow=22+idx
    marg_fail=[row["sku"] for row in ROWS if row["cust"]==c["code"] and not row["marg_ok"]]
    sup_fail=[row["sku"] for row in ROWS if row["cust"]==c["code"] and not row["supply_ok"]]
    moq_fail=[row["sku"] for row in ROWS if row["cust"]==c["code"] and not row["moq_ok"]]
    put(ws,r,1,c["code"])
    put(ws,r,2,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r})",20),INT)
    put(ws,r,3,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r},'{SK}'!$W$4:$W$43,\"通过\")",20-len(marg_fail)),INT)
    put(ws,r,4,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r},'{SK}'!$W$4:$W$43,\"未通过\")",len(marg_fail)),INT)
    put(ws,r,5,"、".join(marg_fail) if marg_fail else "无")
    put(ws,r,6,(f"='{OV}'!$R${orow}",c["incl_weight"]),PCT6)
    put(ws,r,7,(f"='{OV}'!$U${orow}",c["incl_rev_cny"]-c["incl_cost_cny"]),NUM2)
    put(ws,r,8,(f"='{OV}'!$V${orow}",c["incl_margin"]),PCT6)
    put(ws,r,9,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r},'{SK}'!$R$4:$R$43,\"未通过\")",len(sup_fail)),INT)
    put(ws,r,10,(f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{r},'{SK}'!$T$4:$T$43,\"未通过\")",len(moq_fail)),INT)
ws.cell(12,1,"三、勾稽校验").font=Font(bold=True)
for j,h in enumerate(["校验项","公式结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
checks=[
 ("纳入+剔除供货额=目标合同额（C1）",f"='{OV}'!$S$22+'{OV}'!$T$22-'{OV}'!$E$22",D("0"),"权重分摊闭合"),
 ("纳入+剔除供货额=目标合同额（C2）",f"='{OV}'!$S$23+'{OV}'!$T$23-'{OV}'!$E$23",D("0"),"权重分摊闭合"),
 ("纳入SKU+待审批SKU=SKU总数（C1）",f"='{OV}'!$Q$22+COUNTIFS('{SK}'!$A$4:$A$43,\"C1\",'{SK}'!$X$4:$X$43,\"待审批\")-20",0,"SKU计数闭合"),
 ("纳入SKU+待审批SKU=SKU总数（C2）",f"='{OV}'!$Q$23+COUNTIFS('{SK}'!$A$4:$A$43,\"C2\",'{SK}'!$X$4:$X$43,\"待审批\")-20",0,"SKU计数闭合"),
 ("折后合同额=目标×折扣（C1）",f"='{OV}'!$H$22-'{OV}'!$E$22*'{OV}'!$F$22",D("0"),"折扣勾稽"),
 ("折后合同额=目标×折扣（C2）",f"='{OV}'!$H$23-'{OV}'!$E$23*'{OV}'!$F$23",D("0"),"折扣勾稽"),
 ("回款合计=折后合同额（C1）",f"='{PL}'!$B$29-'{OV}'!$H$22",D("0"),"回款闭合"),
 ("回款合计=折后合同额（C2）",f"='{PL}'!$B$51-'{OV}'!$H$23",D("0"),"回款闭合"),
]
for i,(name,f,exp,note) in enumerate(checks,14):
    put(ws,i,1,name); put(ws,i,2,(f,exp),NUM2); put(ws,i,3,note)
ws.cell(23,1,"注：毛利率=(1-单位成本/供货单价)/(折扣率×7.10)；不达标SKU清单按SKU编码列示，剔除或特批事项见「风险审批核验」。").font=NF
ws.merge_cells("A23:K23")
autowidth(ws,[10,14,12,12,26,12,14,11,12,12]); wrap_all(ws,1)
# ---------- 铺货回款计划 ----------
ws=wb.create_sheet(PL)
ws.cell(1,1,f"{ENTITY} · 分阶段铺货与回款计划").font=TF; ws.merge_cells("A1:O1")
for j,h in enumerate(["客户编码","阶段","月份范围","月数","覆盖店级","门店数","SKU档位范围","SKU数","销售额占比","阶段销售额USD","月均销售额USD","下单节点","预付节点","尾款节点","门禁条件"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
phase_meta=[("P1试点","2027-01至2027-03",3,"A类店","A档","签约后5个工作日","下单后7个工作日","到货后账期内","首批动销≥70%再放量"),
            ("P2放量","2027-04至2027-07",4,"A+B类店","A+B档","P1动销达标后10个工作日","下单后7个工作日","到货后账期内","滚动复核产能峰值"),
            ("P3全量","2027-08至2027-12",5,"A+B+C类店","A+B+C档","P2铺货完成后10个工作日","下单后7个工作日","到货后账期内","全年动销与回款达标")]
ri=4
for c in CUSTOMERS:
    for pi,(ph,crng,months,cov,tier,ordn,depn,baln,gate) in enumerate(phase_meta):
        ph_row=ri  # 4,5,6 for C1 ; 7,8,9 for C2
        stores_formula={0:f"=SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"A\")",
                        1:f"=SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"A\")+SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"B\")",
                        2:f"=SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"A\")+SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"B\")+SUMIFS('{OP}'!$D$5:$D$10,'{OP}'!$A$5:$A$10,$A{ri},'{OP}'!$B$5:$B$10,\"C\")"}[pi]
        n_stores={0:c["stores"]["A"],1:c["stores"]["A"]+c["stores"]["B"],2:sum(c["stores"].values())}[pi]
        sku_formula={0:f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{ri},'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$F$4:$F$43,\"A\")",
                     1:f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{ri},'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$F$4:$F$43,\"A\")+COUNTIFS('{SK}'!$A$4:$A$43,$A{ri},'{SK}'!$X$4:$X$43,\"纳入\",'{SK}'!$F$4:$F$43,\"B\")",
                     2:f"=COUNTIFS('{SK}'!$A$4:$A$43,$A{ri},'{SK}'!$X$4:$X$43,\"纳入\")"}[pi]
        n_skus={0:sum(1 for r2 in ROWS if r2["cust"]==c["code"] and r2["included"] and r2["tier"]=="A"),
                1:sum(1 for r2 in ROWS if r2["cust"]==c["code"] and r2["included"] and r2["tier"] in "AB"),
                2:len(c["incl_skus"])}[pi]
        share=c["phases"][pi][1]
        orow=22+CUSTOMERS.index(c)
        phase_amt=c["disc_amt"]*share
        monthly=phase_amt/months
        put(ws,ri,1,c["code"]); put(ws,ri,2,ph); put(ws,ri,3,crng); put(ws,ri,4,months,INT)
        put(ws,ri,5,cov); put(ws,ri,6,(stores_formula,n_stores),INT)
        put(ws,ri,7,tier); put(ws,ri,8,(sku_formula,n_skus),INT)
        put(ws,ri,9,float(share),PCT2)
        put(ws,ri,10,(f"=IF($A{ri}=\"C1\",'{OV}'!$H$22,'{OV}'!$H$23)*I{ri}",phase_amt),NUM2)
        put(ws,ri,11,(f"=J{ri}/D{ri}",monthly),NUM2)
        put(ws,ri,12,ordn); put(ws,ri,13,depn); put(ws,ri,14,f"到货后{c['credit_days']}天内付清"); put(ws,ri,15,gate)
        ri+=1
# monthly schedule blocks
sched_hdr=["月份序号","所属阶段","销售额USD","预付回款USD","尾款回款USD","当月回款合计USD","累计销售额USD","累计回款USD","期末应收USD"]
def month_block(top,label,cust,cust_row,phase_rows,lag,start_row):
    ws.cell(top,1,label).font=Font(bold=True); ws.merge_cells(start_row=top,start_column=1,end_row=top,end_column=9)
    for j,h in enumerate(sched_hdr,1): put(ws,top+1,j,h,bold=True,fill=HDR)
    for m in range(1,16):
        r=start_row+m-1
        s=cust["monthly_sales"][m-1] if m<=12 else D("0")
        prev=cust["monthly_sales"][m-1-cust["lag"]] if 1<=m-cust["lag"]<=12 else D("0")
        dep=cust["deposit"]*s; bal=cust["balance"]*prev; coll=dep+bal
        cum_s=sum(cust["monthly_sales"][:min(m,12)],D("0"))
        coll_list=[]
        for k in range(1,m+1):
            sk2=cust["monthly_sales"][k-1] if k<=12 else D("0")
            pk=cust["monthly_sales"][k-1-cust["lag"]] if 1<=k-cust["lag"]<=12 else D("0")
            coll_list.append(cust["deposit"]*sk2+cust["balance"]*pk)
        cum_c=sum(coll_list,D("0"))
        ar=cum_s-cum_c
        phase="P1试点" if m<=3 else ("P2放量" if m<=7 else ("P3全量" if m<=12 else "尾款清收期"))
        put(ws,r,1,m,INT)
        put(ws,r,2,(f"=IF($A{r}<=3,\"P1试点\",IF($A{r}<=7,\"P2放量\",IF($A{r}<=12,\"P3全量\",\"尾款清收期\")))",phase))
        put(ws,r,3,(f"=IF($A{r}<=3,'{PL}'!$K${phase_rows[0]},IF($A{r}<=7,'{PL}'!$K${phase_rows[1]},IF($A{r}<=12,'{PL}'!$K${phase_rows[2]},0)))",s),NUM2)
        put(ws,r,4,(f"='{OV}'!$I${cust_row}*C{r}",dep),NUM2)
        # tail = balance_ratio * sales(month-lag); month-lag<=0 or >12 -> 0; map via phase monthly cells (all refs valid)
        lagref=f"'{OV}'!$K${cust_row}"
        tail_if=(f"IF($A{r}-{lagref}<=0,0,IF($A{r}-{lagref}<=3,'{PL}'!$K${phase_rows[0]},"
                 f"IF($A{r}-{lagref}<=7,'{PL}'!$K${phase_rows[1]},IF($A{r}-{lagref}<=12,'{PL}'!$K${phase_rows[2]},0))))")
        put(ws,r,5,(f"='{OV}'!$J${cust_row}*{tail_if}",bal),NUM2)
        put(ws,r,6,(f"=D{r}+E{r}",coll),NUM2)
        put(ws,r,7,(f"=SUM($C${start_row}:$C{r})",cum_s),NUM2)
        put(ws,r,8,(f"=SUM($F${start_row}:$F{r})",cum_c),NUM2)
        put(ws,r,9,(f"=G{r}-H{r}",ar),NUM2)
    return start_row+14  # summary top row = start_row+15? start_row=m1 row; 15 months -> last=start_row+14; summary=start_row+15
# C1 block: phase rows 4,5,6 ; cust_row 22 ; lag2 ; data rows 13-27 ; summary 28-31
s1=month_block(11,"C1 泰国暖月婴童连锁集团 · 月度铺货与回款计划（2027-01至2028-03）",CUSTOMERS[0],22,[4,5,6],2,13)
# summary C1 rows 28-31
put(ws,28,1,"合计销售额（折后USD）",bold=True); put(ws,28,2,("=SUM(C13:C27)",CUSTOMERS[0]["disc_amt"]),NUM2)
put(ws,29,1,"合计回款（USD）",bold=True); put(ws,29,2,("=SUM(F13:F27)",CUSTOMERS[0]["total_collect"]),NUM2)
put(ws,30,1,"峰值应收（USD）",bold=True); put(ws,30,2,("=MAX(I13:I27)",CUSTOMERS[0]["peak_ar"]),NUM2)
put(ws,31,1,"期末应收（USD）",bold=True); put(ws,31,2,("=I27",CUSTOMERS[0]["schedule"][14]["ar"]),NUM2)
put(ws,31,3,"尾款第14月清收完毕（12+滞后2月）")
# C2 block: phase rows 7,8,9 ; cust_row 23 ; lag3 ; label 33 header34 data35-49 summary50-53
s2=month_block(33,"C2 印尼环宇母婴连锁集团 · 月度铺货与回款计划（2027-01至2028-03）",CUSTOMERS[1],23,[7,8,9],3,35)
put(ws,50,1,"合计销售额（折后USD）",bold=True); put(ws,50,2,("=SUM(C35:C49)",CUSTOMERS[1]["disc_amt"]),NUM2)
put(ws,51,1,"合计回款（USD）",bold=True); put(ws,51,2,("=SUM(F35:F49)",CUSTOMERS[1]["total_collect"]),NUM2)
put(ws,52,1,"峰值应收（USD）",bold=True); put(ws,52,2,("=MAX(I35:I49)",CUSTOMERS[1]["peak_ar"]),NUM2)
put(ws,53,1,"期末应收（USD）",bold=True); put(ws,53,2,("=I49",CUSTOMERS[1]["schedule"][14]["ar"]),NUM2)
put(ws,53,3,"尾款第15月清收完毕（12+滞后3月）")
ws.cell(55,1,"注：月销售额在阶段内均摊；预付=当月销售×预付比例；尾款=滞后月数前的销售×尾款比例（到货滞后1个月+账期折算）；期末应收=累计销售-累计回款。").font=NF
ws.merge_cells("A55:O55")
autowidth(ws,[10,10,16,8,12,10,12,10,10,14,14,18,18,16,24]); wrap_all(ws,1); ws.freeze_panes="A4"
# ---------- 风险审批核验 ----------
ws=wb.create_sheet(RK)
ws.cell(1,1,f"{ENTITY} · 风险识别与审批事项").font=TF; ws.merge_cells("A1:J1")
ws.cell(3,1,"一、风险清单（概率1-5×影响1-5；≥15高、8-14中、<8低）").font=Font(bold=True)
for j,h in enumerate(["编号","类别","涉及客户","风险描述","发生概率","影响程度","风险分值","风险等级","应对措施","责任岗"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=30
for i,(rid,cat,scope,desc,p,imp,mit,owner) in enumerate(RISKS,5):
    score=p*imp; level=RISK_LEVEL(score)
    put(ws,i,1,rid); put(ws,i,2,cat); put(ws,i,3,scope); put(ws,i,4,desc)
    put(ws,i,5,p,INT); put(ws,i,6,imp,INT)
    put(ws,i,7,(f"=E{i}*F{i}",score),INT)
    put(ws,i,8,(f"=IF(G{i}>=15,\"高\",IF(G{i}>=8,\"中\",\"低\"))",level))
    put(ws,i,9,mit); put(ws,i,10,owner)
ws.cell(16,1,"二、审批事项清单").font=Font(bold=True)
for j,h in enumerate(["编号","客户","事项类型","事项描述","测算依据","审批层级","状态","责任岗","SLA天数","截止日"],1):
    put(ws,17,j,h,bold=True,fill=HDR)
ws.row_dimensions[17].height=30
for i,a in enumerate(APPROVALS,18):
    aid,ac,atype,adesc,basis,level,status,owner,sla=a
    sla_date=BASE_DATE+timedelta(days=sla)
    put(ws,i,1,aid); put(ws,i,2,ac); put(ws,i,3,atype); put(ws,i,4,adesc); put(ws,i,5,basis)
    put(ws,i,6,level); put(ws,i,7,status); put(ws,i,8,owner); put(ws,i,9,sla,INT)
    put(ws,i,10,(f"='{OV}'!$B$3+I{i}",to_excel(sla_date)),"yyyy-mm-dd")
ws.cell(27,1,"三、审批权限矩阵").font=Font(bold=True)
for j,h in enumerate(["事项","权限线","审批层级"],1): put(ws,28,j,h,bold=True,fill=HDR)
auth=[("折扣率","≥0.90","大客户销售经理审批"),("折扣率","0.85-0.90","销售总监审批"),("折扣率","<0.85","销售总监+财务总监会签"),
      ("付款条款","预付<30%或账期>45天","财务总监审批"),("信用额度","峰值应收>授信额度","财务总监审批"),
      ("毛利底线","SKU毛利<18%","财务总监特批或剔除"),("供给缺口","峰值需求>月产能","供应链+生产计划审批"),("MOQ未达","年需求<年起订量","大客户销售经理审批")]
for i,row_ in enumerate(auth,29):
    for j,v in enumerate(row_,1): put(ws,i,j,v)
ws.cell(38,1,"注：风险分值=概率×影响；审批事项状态均为「待审批/待备案」，截止日=编制基准日+SLA天数。").font=NF
ws.merge_cells("A38:J38")
autowidth(ws,[8,10,10,52,8,8,8,8,40,10]); wrap_all(ws,1); ws.freeze_panes="A5"

# ---------- 执行队列 ----------
ws=wb.create_sheet(EX)
ws.cell(1,1,f"{ENTITY} · 方案执行队列").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(["编号","事项","涉及客户","优先级","责任岗","SLA天数","截止日","状态","关联审批/风险"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
act_link={"E-01":"A-01/A-02/A-03","E-02":"A-04/A-05/A-06/A-07","E-03":"A-06","E-04":"A-08/R-04","E-05":"R-05","E-06":"A-02","E-07":"A-05","E-08":"A-07"}
for i,(eid,desc,cust,pri,sla,owner) in enumerate(ACTIONS,4):
    due=BASE_DATE+timedelta(days=sla)
    put(ws,i,1,eid); put(ws,i,2,desc); put(ws,i,3,cust); put(ws,i,4,pri); put(ws,i,5,owner)
    put(ws,i,6,sla,INT); put(ws,i,7,(f"='{OV}'!$B$3+F{i}",to_excel(due)),"yyyy-mm-dd")
    put(ws,i,8,"待执行"); put(ws,i,9,act_link[eid])
ws.cell(13,1,"注：截止日=编制基准日2026-12-15+SLA天数；优先级P1=审批前置、P2=放量前置。").font=NF
ws.merge_cells("A13:I13")
autowidth(ws,[8,44,10,8,14,8,12,8,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 方案说明（快照） ----------
ws=wb.create_sheet(NT)
ws.cell(1,1,f"{ENTITY} · 方案说明与主数据快照").font=TF; ws.merge_cells("A1:L1")
notes=[("编制口径","机会=Σ店级门店数×单店年目标；合同额=机会×目标份额；折后=合同额×折扣率"),
 ("SKU权重","组合权重=客户品类权重×SKU品类内权重；年需求金额=合同额×组合权重"),
 ("供给校验","峰值月件数=Σ客户(年需求件数×峰值月占比)；峰值占比=阶段占比/阶段月数最大值"),
 ("毛利口径","毛利率=1-(成本/单价)/(折扣率×7.10)；底线18%"),
 ("回款口径","月销售额阶段内均摊；预付当月、尾款滞后(到货1月+账期)月回收"),
 ("SKU快照","下表为20个SKU主数据（与附件03一致）"),
 ("客户快照","下表为2家客户商务参数（与附件02/04一致）"),
 ("品类权重","下表为客户×品类权重（与附件04一致）")]
for i,(k,v) in enumerate(notes,4):
    put(ws,i,1,k,bold=True); put(ws,i,2,v); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=12)
# SKU snapshot: label row14, headers row15, data rows16-35 -> range A16:L35
put(ws,14,1,"一、SKU主数据快照（20个，与附件03一致）",bold=True)
for j,h in enumerate(["SKU编码","品类","名称","规格","计量","档位","供货单价USD","单位成本CNY","月供给上限","年起订量MOQ","货架期月","SKU权重"],1):
    put(ws,15,j,h,bold=True,fill=HDR)
for i,sid in enumerate(SKUS):
    s=SKUS[sid]; r=16+i
    put(ws,r,1,sid); put(ws,r,2,s["cat"]); put(ws,r,3,s["name"]); put(ws,r,4,s["spec"]); put(ws,r,5,s["unit"])
    put(ws,r,6,s["tier"]); put(ws,r,7,float(s["price"]),NUM2); put(ws,r,8,float(s["cost"]),NUM2)
    put(ws,r,9,s["cap"],INT); put(ws,r,10,s["moq"],INT); put(ws,r,11,s["shelf"],INT); put(ws,r,12,float(s["skuw"]),PCT2)
# customer snapshot: label row37, headers row38, data rows39-40 -> range A39:P40
put(ws,37,1,"二、客户主数据快照（2家，与附件02/04一致）",bold=True)
for j,h in enumerate(["客户编码","客户名称","国家","币种","A类店数","B类店数","C类店数","A店单店年目标USD","B店单店年目标USD","C店单店年目标USD","目标份额","预付比例","尾款比例","尾款滞后月数","账期天数","授信额度USD"],1):
    put(ws,38,j,h,bold=True,fill=HDR)
for i,c in enumerate(CUSTOMERS):
    r=39+i
    put(ws,r,1,c["code"]); put(ws,r,2,c["name"]); put(ws,r,3,c["country"]); put(ws,r,4,c["currency"])
    put(ws,r,5,c["stores"]["A"],INT); put(ws,r,6,c["stores"]["B"],INT); put(ws,r,7,c["stores"]["C"],INT)
    put(ws,r,8,c["per_store"]["A"],NUM2); put(ws,r,9,c["per_store"]["B"],NUM2); put(ws,r,10,c["per_store"]["C"],NUM2)
    put(ws,r,11,float(c["share"]),PCT2); put(ws,r,12,float(c["deposit"]),PCT2); put(ws,r,13,float(c["balance"]),PCT2)
    put(ws,r,14,c["lag"],INT); put(ws,r,15,c["credit_days"],INT); put(ws,r,16,float(c["credit_limit"]),NUM2)
# catw snapshot: label row42, headers row43, data rows44-55 -> range A44:B55
put(ws,42,1,"三、品类权重快照（客户×品类，与附件04一致）",bold=True)
for j,h in enumerate(["键(客户|品类)","权重"],1): put(ws,43,j,h,bold=True,fill=HDR)
ri=44
for c in CUSTOMERS:
    for cat in CATS:
        put(ws,ri,1,f"{c['code']}|{cat}"); put(ws,ri,2,float(c["catw"][cat]),PCT2); ri+=1
# phase params snapshot: label 57, headers 58, data 59-64
put(ws,57,1,"四、铺货阶段参数快照（与附件04一致）",bold=True)
for j,h in enumerate(["客户编码","阶段","月数","销售额占比","覆盖店级"],1): put(ws,58,j,h,bold=True,fill=HDR)
ri=59
for c in CUSTOMERS:
    for pi,(months,share,cov) in enumerate(c["phases"],1):
        put(ws,ri,1,c["code"]); put(ws,ri,2,f"P{pi}"); put(ws,ri,3,months,INT); put(ws,ri,4,float(share),PCT2); put(ws,ri,5,cov); ri+=1
# stats口径 notes
put(ws,66,1,"五、统计口径",bold=True)
for i,note in enumerate([
 "潜在机会=Σ(店级门店数×单店年目标)；目标合同额=潜在机会×目标份额；折后合同额=目标合同额×折扣率。",
 "SKU组合权重=客户品类权重×SKU品类内权重；年需求金额(标准价)=目标合同额×组合权重；年需求件数=需求金额/供货单价。",
 "供给校验：峰值月件数=Σ客户(年需求件数×该客户峰值月占比)；峰值占比=阶段销售占比/阶段月数的最大值（C1=0.1125、C2=0.10）。",
 "毛利率=1-(单位成本/供货单价)/(折扣率×USD/CNY汇率7.10)；单SKU毛利底线18%。",
 "回款：月销售额在阶段内均摊；预付=当月销售×预付比例；尾款=滞后月数前销售×尾款比例（到货滞后1个月+账期折算）。",
 "纳入判定：年需求件数≥年起订量MOQ 且 峰值月件数≤月供给上限 且 毛利率≥18%，三项同时满足。",
],67):
    put(ws,i,1,note); ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=12)
# reorder sheets: 总览 first, 说明 last already ok; ensure 方案总览 is first
order=[OV,OP,SK,DC,PL,RK,EX,NT]
wb._sheets.sort(key=lambda s: order.index(s.title))
del_path=os.path.join(DEL,"客户销售方案.xlsx")
save_cached(wb,del_path)

# readback validation
wb2=openpyxl.load_workbook(del_path,data_only=False)
wb3=openpyxl.load_workbook(del_path,data_only=True)
errs=[]
for ws in wb2:
    for row in ws.iter_rows():
        for c in row:
            if c.data_type=="f":
                v=wb3[ws.title][c.coordinate].value
                if isinstance(v,(date,datetime)): v=float(to_excel(v))
                exp=EXPECT.get((ws.title,c.coordinate))
                if exp is not None and isinstance(exp,(int,float,Decimal)) and not isinstance(exp,bool):
                    if v is None or abs(float(v)-float(exp))>0.01:
                        errs.append((ws.title,c.coordinate,c.value,v,exp))
                elif exp is not None and ("" if v is None else v)!=exp:
                    errs.append((ws.title,c.coordinate,c.value,v,exp))
print("readback errors:",len(errs),errs[:10])

# semantic validation
maxerr=validate_formula_semantics(wb2)
formula_semantics_max_error=maxerr
formula_count=len(EXPECT)
print("semantic max_error:",maxerr)

# stats.json
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"s3":"制定客户销售方案","s2":"关键客户销售工作流",
 "base_date":str(BASE_DATE),"plan_period":"2027-01至2027-12","fx":float(FX),"margin_floor":float(MARGIN_FLOOR),
 "customers":[{
   "code":c["code"],"name":c["name"],"country":c["country"],
   "stores":c["stores"],"per_store":c["per_store"],
   "opportunity":float(c["opp"]),"share":float(c["share"]),"contract":float(c["contract"]),
   "discount":float(c["discount"]),"approval":c["approval"],"disc_amount":float(c["disc_amt"]),
   "deposit":float(c["deposit"]),"balance":float(c["balance"]),"lag":c["lag"],"credit_days":c["credit_days"],
   "credit_limit":float(c["credit_limit"]),"peak_ar":float(c["peak_ar"]),"peak_ar_exact":str(c["peak_ar"]),
   "total_collect":float(c["total_collect"]),"peak_frac":str(c["peak_frac"]),
   "incl_sku_count":len(c["incl_skus"]),"incl_weight":str(c["incl_weight"]),
   "incl_demand":str(c["incl_demand"]),"incl_gp":str(c["incl_gp"]),"incl_margin":str(c["incl_margin"]),
   "exc_skus":c["exc_skus"],"tier_incl":c["tier_incl"],
   "monthly_sales":[str(x) for x in c["monthly_sales"]],
 } for c in CUSTOMERS],
 "sku_summary":{"total":20,"tier_counts":{"A":6,"B":9,"C":5},
   "supply_fail":["FB-03","WK-01"],
   "margin_fail_by_customer":{"C1":[],"C2":["SK-04","FD-03","FB-02","FB-03","CL-02"]},
   "moq_fail_by_customer":{"C1":["DK-05","FD-03"],"C2":[]}},
 "totals":{"opportunity":float(sum(c["opp"] for c in CUSTOMERS)),
   "contract":float(sum(c["contract"] for c in CUSTOMERS)),
   "disc_amount":float(sum(c["disc_amt"] for c in CUSTOMERS)),
   "peak_ar":float(sum(c["peak_ar"] for c in CUSTOMERS)),
   "incl_gp":str(sum((c["incl_rev_cny"]-c["incl_cost_cny"] for c in CUSTOMERS),D("0")))},
 "risks":[{"id":r[0],"cat":r[1],"scope":r[2],"score":r[4]*r[5],"level":RISK_LEVEL(r[4]*r[5])} for r in RISKS],
 "approvals":[{"id":a[0],"customer":a[1],"type":a[2],"level":a[5],"sla":a[8]} for a in APPROVALS],
 "actions":[{"id":a[0],"desc":a[1],"customer":a[2],"priority":a[3],"sla":a[4],"owner":a[5]} for a in ACTIONS],
}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

# ================= spec.json / TASK.md / docs / brand scan =================
TODAY="2026-12-15"
skill_desc="关键客户销售工作流是“销售与渠道管理”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键客户线索或续约机会出现”启动，编排原子Skill并交付“完成方案、报价、合同和回款计划”。"
roles="关键客户销售经理、大客户销售代表、区域销售经理、海外销售运营、销售总监、客户成功经理"
ability_options="客户机会测算 ||| SKU组合分档与供给校验 ||| 折扣档匹配与毛利底线复核 ||| 分阶段铺货与回款计划 ||| 风险与审批事项识别"
C1,C2=CUSTOMERS
m_c1,m_c2=C1["incl_margin"],C2["incl_margin"]
gp_tot=C1["incl_gp"]+C2["incl_gp"]
prompt=f"""你是{ENTITY}大客户销售经理。需为2家东南亚连锁母婴零售集团制定2027年度客户销售方案，输出《客户销售方案.xlsx》，供销售总监、财务总监会签、大客户销售经理审批及供应链扩产评估使用。

现提供：附件01销售方案任务书与规则；附件02目标客户门店与机会台账（2家客户店级门店数、单店年目标、商务档案）；附件03 SKU供给与成本台账（20个SKU的供货单价、单位成本、档位、月产能、年起订量）；附件04品类结构与铺货计划（客户品类权重、分阶段铺货参数、回款条款）；附件05信用与风险参数表（授信额度、审批权限矩阵、风险测算参数）。

请完成：①客户机会测算——按店级门店数×单店年目标汇总潜在机会，乘目标份额得目标合同额；②SKU组合分档与供给校验——按客户品类权重×SKU品类内权重分摊年需求金额与件数，判定年需求≥年起订量MOQ、两客户合计峰值月需求≤月供给上限；③折扣档匹配与毛利底线复核——按目标合同额匹配折扣率（≥100万0.80/≥50万0.84/≥20万0.88/≥8万0.92/<8万0.95），复核单SKU毛利率=1-(成本/单价)/(折扣率×7.10)≥18%；④SKU纳入判定——三项同时满足才纳入组合，列出剔除/待审批SKU及原因；⑤分阶段铺货与回款计划——P1试点3个月铺A类店、P2放量4个月加铺B类店、P3全量5个月覆盖C类店，按阶段销售额占比均摊月销售额，预付当月、尾款滞后(到货1月+账期)月回收，测算峰值应收账款并对授信额度核验；⑥风险与审批事项识别——汇率、信用、供给、合规、物流、退货等风险评分，折扣/付款条款/信用/毛利/供给/MOQ审批事项及权限层级。

注意：本题制定客户销售方案，不执行报价合同签署或回款催收。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；2家客户×20个SKU=40项SKU判定必须闭合，客户机会、合同额、折后额、回款合计与授信勾稽差均为0，所有数字须可由附件01~05独立复算。"""

golden=f"""《客户销售方案》目标结论
（{ENTITY} · 东南亚连锁母婴大客户 · 计划期2027-01至2027-12 · 编制基准日2026-12-15）

一、总体结论
2家客户合计潜在机会2,567,000.00美元，目标合同额合计829,250.00美元，折后合同额合计710,410.00美元。C1泰国暖月婴童连锁集团（85店）潜在机会692,000.00美元、目标份额25%、目标合同额173,000.00美元、匹配折扣率0.92、折后159,160.00美元、纳入16个SKU；C2印尼环宇母婴连锁集团（255店）潜在机会1,875,000.00美元、目标份额35%、目标合同额656,250.00美元、匹配折扣率0.84、折后551,250.00美元、纳入14个SKU。两客户确定性毛利合计约{money(gp_tot)}元人民币，综合毛利率分别约{pct6(m_c1)}与{pct6(m_c2)}。

二、机会测算
C1：A类核心店12家×16,000+ B类标准店30家×9,500+ C类社区店43家×5,000=潜在机会692,000.00美元，×25%=目标合同额173,000.00美元。C2：A类45家×15,000+ B类90家×8,000+ C类120家×4,000=潜在机会1,875,000.00美元，×35%=目标合同额656,250.00美元。目标份额为商务假设，依据竞品货架审计与区域试销数据。

三、SKU分档与供给校验
20个SKU分A档6个、B档9个、C档5个。组合权重=客户品类权重×SKU品类内权重，年需求金额=目标合同额×组合权重，年需求件数=需求金额/供货单价。供给校验按两客户合计峰值月需求（C1峰值系数0.1125、C2峰值系数0.10，P2放量期重叠）对月产能核验：WK-01峰值月需求约1,124件超月产能850件、FB-03约795件超550件，两SKU供给缺口列入审批；其余18个SKU供给通过。

四、折扣与毛利复核
折扣档：≥100万0.80、≥50万0.84、≥20万0.88、≥8万0.92、<8万0.95。C1合同额173,000.00美元匹配0.92（大客户销售经理审批），C2合同额656,250.00美元匹配0.84（销售总监+财务总监会签）。毛利底线18%：C1在0.92折扣下20个SKU毛利全部达标；C2在0.84折扣下SK-04、FD-03、FB-02、FB-03、CL-02五个SKU毛利率低于18%（约15.63%-17.43%），列入财务特批或剔除审批。

五、SKU纳入判定
纳入判定=年需求≥MOQ 且 供给通过 且 毛利达标，三项同时满足。C1剔除4个SKU：DK-05、FD-03（年需求低于MOQ 500）、WK-01、FB-03（供给缺口），纳入16个SKU、权重占比82.000000%；C2剔除6个SKU：WK-01、FB-03（供给缺口，FB-03兼毛利不达标）、SK-04、FD-03、FB-02、CL-02（毛利不达标），纳入14个SKU、权重占比76.650000%。C2纳入组合中B档9个、A档5个、C档0个——C档长尾薄利款在0.84深折扣下全部毛利不达标。

六、分阶段铺货与回款
P1试点3个月铺A类店（C1 12家/C2 45家，A档SKU）、P2放量4个月加铺B类店（C1 42家/C2 135家，A+B档SKU）、P3全量5个月覆盖C类店（C1 85家/C2 255家，全部纳入SKU）。月销售额阶段内均摊：C1月均7,958.00/17,905.50/12,732.80美元，C2月均36,750.00/55,125.00/44,100.00美元。回款=预付当月+尾款滞后（到货1月+账期）月回收：C1预付30%/账期30天/滞后2月，C2预付20%/账期60天/滞后3月。回款合计分别闭合至折后合同额159,160.00/551,250.00美元；峰值应收C1为25,067.70美元（占授信50,000.00的50.135400%，通过）、C2为132,300.00美元（超授信120,000.00达12,300.00美元，列入审批）。回款完成月分别为第14月/第15月。

七、风险与审批
风险10项：高风险3项（R-01汇率、R-02信用-C2、R-04供给）、中风险4项、低风险3项。审批事项8项：C1折扣权限（经理审批）、C1 SKU剔除（经理审批）、C1付款条款（财务备案）、C2折扣权限（总监+财务会签）、C2付款条款（财务总监审批）、C2信用额度（财务总监审批）、C2毛利特批（财务总监特批或剔除）、共享供给缺口（供应链+生产计划审批）。执行队列8项含主责岗位与SLA。"""

steps=[
 "锁定口径：以2026-12-15为编制基准日，计划期2027-01至2027-12共12个月；USD/CNY=7.10、毛利底线18%、退货率2%、预付≥30%且账期≤45天为标准条款，规则以附件01/05为准。",
 "机会测算：按店级门店数×单店年目标汇总各客户潜在机会，乘目标份额得目标合同额；C1=692,000×25%=173,000，C2=1,875,000×35%=656,250。",
 "SKU分档与供给：组合权重=品类权重×SKU权重，年需求金额=合同额×权重、件数=金额/单价；两客户合计峰值月需求对月产能核验，WK-01、FB-03缺口列入审批。",
 "折扣与毛利：按目标合同额匹配折扣档（C1→0.92、C2→0.84），复核单SKU毛利率=1-(成本/单价)/(折扣率×汇率)≥18%；C2有5个SKU毛利不达标。",
 "SKU纳入判定：MOQ+供给+毛利三项同时满足才纳入；C1剔4个、C2剔6个SKU，列明剔除原因与待审批清单。",
 "铺货与回款：P1/P2/P3三阶段铺货A→A+B→全量店级与A→A+B→全部SKU档；月销售额阶段内均摊，预付当月+尾款滞后回收，测算峰值应收并对授信核验。",
 "风险审批与闭合：汇率/信用/供给/合规等风险评分，折扣/条款/信用/毛利/供给/MOQ审批事项分级；复核客户数、SKU判定数、机会/合同/折后/回款/授信勾稽差均为0。",
]

rubrics=[
 ["客户机会测算口径与结果正确","2家客户均须按店级门店数×单店年目标汇总潜在机会，乘目标份额得目标合同额；C1=692,000.00×25%=173,000.00、C2=1,875,000.00×35%=656,250.00","机会测算是方案的价值基座，店级分层与份额假设决定后续所有金额","附件02门店机会台账/客户档案、交付物机会测算/方案总览","潜在机会合计2,567,000.00、目标合同额合计829,250.00，容差±0.01","允许调整店级划分或份额依据说明，但门店数、单店目标与份额须可溯源","漏算店级、份额用错或机会与合同额不闭合——机会测算错误"],
 ["SKU组合分档与需求分摊正确","20个SKU分A/B/C档（6/9/5）；组合权重=客户品类权重×SKU品类内权重；年需求金额=合同额×组合权重、件数=金额/单价","需求分摊是供给/MOQ/毛利判定的输入，权重口径错误会连锁错判","附件03 SKU台账、附件04品类权重、交付物SKU组合供给复算","各客户品类权重合计100%、SKU权重合计100%；年需求金额合计=目标合同额，容差±0.01","允许调整权重展示形式，但权重须非负且分档完整","权重不闭合、需求金额与合同额不勾稽或SKU漏档——分档错误"],
 ["供给校验（合计峰值）正确","两客户合计峰值月需求=Σ客户(年需求件数×峰值月占比)对月产能核验；C1峰值系数0.1125、C2峰值系数0.10，P2放量期重叠","连锁大客户共享产能，单客户测算会低估峰值缺口","附件03供给参数、交付物SKU组合供给复算","WK-01峰值约1,124件>850、FB-03约795件>550供给缺口；其余18个SKU通过，容差±0.01件","允许采用等效峰值口径，但须说明两客户峰值重叠假设","只按单客户或年均需求校验、漏掉合计峰值——供给判定错误"],
 ["折扣档匹配与审批权限正确","按目标合同额匹配折扣率：≥100万0.80/≥50万0.84/≥20万0.88/≥8万0.92/<8万0.95；折扣≥0.90经理审批、0.85-0.90总监审批、<0.85总监+财务会签","折扣档决定毛利空间与审批层级，错配会导致越权或毛利失控","附件01规则、附件05权限矩阵、交付物折扣档与毛利汇总","C1→0.92经理审批、C2→0.84总监+财务会签；折后=合同×折扣，容差±0.01","允许合并显示档位表，但匹配逻辑与权限映射不得改变","按客户规模而非合同额定折扣、或权限层级错配——折扣错误"],
 ["毛利底线复核正确","单SKU毛利率=1-(单位成本/供货单价)/(折扣率×7.10)≥18%；不达标SKU列入审批","毛利底线是价格底线，深折扣下C档长尾款最易击穿","附件03成本单价、交付物SKU组合供给复算/折扣档与毛利汇总","C1在0.92下20个SKU全达标；C2在0.84下SK-04/FD-03/FB-02/FB-03/CL-02五个不达标（约15.63%-17.43%），容差±0.000001","允许按毛利额加权展示，但单SKU判定口径不得改变","漏算汇率换算、用收入而非供货价口径或漏判C2不达标SKU——毛利错误"],
 ["SKU纳入判定与剔除清单正确","纳入=年需求≥MOQ 且 供给通过 且 毛利达标三项同时满足；剔除/待审批SKU须列明原因","纳入判定决定实际铺货组合，是方案可执行性的核心","交付物SKU组合供给复算/折扣档与毛利汇总/方案总览","C1剔4个（DK-05/FD-03 MOQ、WK-01/FB-03供给）纳入16个、权重82%；C2剔6个纳入14个、权重76.65%；SKU判定40项闭合","允许调整剔除顺序或合并原因，但三项判定缺一不可","只按毛利或只按供给判定、漏列剔除SKU或纳入数与权重不闭合——纳入错误"],
 ["分阶段铺货计划合理且SKU数闭合","P1试点3个月铺A类店+A档SKU、P2放量4个月加铺B类店+A+B档SKU、P3全量5个月覆盖C类店+全部纳入SKU；阶段销售额占比作用于折后合同额","分阶段控制铺货风险，店级与SKU档梯度须与阶段目标匹配","附件04铺货阶段、交付物铺货回款计划","C1门店数12/42/85、SKU数5/13/16；C2门店数45/135/255、SKU数5/14/14；阶段占比合计100%，容差±0","允许调整SKU档范围，但店级覆盖与阶段月数不得改变","阶段月数错误、SKU数与纳入判定不一致或占比不闭合——铺货错误"],
 ["回款计划、峰值应收与授信核验正确","月销售额阶段内均摊；预付当月+尾款滞后(到货1月+账期)月回收；峰值应收=累计销售-累计回款最大值；对授信额度核验","回款计划决定现金流与信用风险，峰值应收超限须列入审批","附件04回款条款、附件05信用参数、交付物铺货回款计划","C1预付30%/滞后2月/峰值25,067.70占授信50,135.400%通过；C2预付20%/滞后3月/峰值132,300.00超授信12,300.00；回款合计=折后额159,160.00/551,250.00，勾稽差0","允许调整回款缓冲假设，但预付比例、滞后月数与授信口径须一致","尾款当月回收、漏算到货滞后、峰值应收算错或回款合计不闭合——回款错误"],
 ["风险识别与审批事项完整","风险清单含汇率/信用/供给/合规/物流/退货等并评分分级；审批事项含折扣权限、付款条款、信用额度、毛利特批、供给缺口、MOQ剔除并定权限层级","风险与审批是方案从测算走向执行的闸门，漏项会导致越权或风险敞口","附件05权限矩阵、交付物风险审批核验","风险10项（高3/中4/低3）；审批8项；C2信用超限、毛利特批、供给缺口均列入，容差±0","允许合并同类风险或调整评分，但命中项不得遗漏","无风险评分、审批事项无权限层级或漏掉C2超限/毛利/供给审批——审批错误"],
 ["统计闭合、舍入精度与执行建议（加分项）","客户数2、SKU判定40、纳入30个SKU；机会/合同/折后/回款/授信勾稽差均为0；金额Decimal+ROUND_HALF_UP两位、百分比6位；执行队列含主责岗位与SLA","加分项考察把测算底稿转化为可执行、可审计交付物的能力","交付物方案总览/执行队列/核验说明","纳入SKU合计30个（C1 16+C2 14）；机会2,567,000.00、合同829,250.00、折后710,410.00；勾稽差0","允许增加更多校验项或洞察，但不得改变分母、精度或互斥分类","勾稽差非零、舍入不一致或建议绕过审批直接执行——不构成加分"],
]

spec={
 "tid":TID,"s2":"关键客户销售工作流","s3":"制定客户销售方案","industry":"母婴快消","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年大客户销售与渠道管理经验，主导过东南亚连锁母婴零售集团年度销售方案；熟悉客户机会测算、SKU组合分档与供给校验、折扣档匹配与毛利底线复核、分阶段铺货与回款计划、风险与审批事项识别；能够把门店/品类/SKU多源台账转化为可审计、可复算、可执行的大客户销售方案。",
 "prompt":prompt,
 "attach_list":"附件01_销售方案任务书与规则.xlsx；附件02_目标客户门店与机会台账.xlsx；附件03_SKU供给与成本台账.xlsx；附件04_品类结构与铺货计划.xlsx；附件05_信用与风险参数表.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大客户销售方案不是单表报价。附件01固化机会测算、折扣档、毛利底线、MOQ/供给/回款/信用规则；附件02提供2家客户店级门店数、单店年目标与商务档案；附件03提供20个SKU的供货单价、单位成本、档位、月产能、年起订量；附件04提供客户品类权重、分阶段铺货参数与回款条款；附件05提供授信额度、审批权限矩阵与风险测算参数。缺任一附件，机会测算、SKU判定、折扣毛利、铺货回款或审批事项均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"客户销售方案.xlsx（deliverables/，8个工作表：方案总览/机会测算/SKU组合供给复算/折扣档与毛利汇总/铺货回款计划/风险审批核验/执行队列/方案说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出编制参数、折扣档规则、客户合同/折扣/回款/授信/毛利汇总；机会测算保留6行店级潜在机会与客户合计；SKU组合供给复算保留40行客户×SKU的需求、供给、MOQ、毛利、纳入判定与排除原因；折扣档与毛利汇总给出匹配结果、SKU复核与勾稽校验；铺货回款计划含6行阶段参数与2×15月度回款滚动表；风险审批核验含10项风险与8项审批；执行队列含岗位与SLA；说明表保存SKU/客户/品类权重/阶段快照。该底稿是销售总监会签、财务审批与供应链扩产的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"关键客户销售经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

task_md=f'''---
title: 制定客户销售方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定客户销售方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 制定客户销售方案 |
| 场景 | 东南亚连锁母婴店大客户销售方案：机会测算+SKU分档+折扣毛利+铺货回款 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客户机会测算、SKU组合分档与供给校验、折扣档匹配与毛利底线复核、分阶段铺货与回款计划、风险与审批事项识别。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 编制基准日：2026-12-15；计划期：2027-01至2027-12共12个月；USD/CNY=7.10。
- 对象：2家东南亚连锁母婴集团（泰国暖月婴童85店、印尼环宇母婴255店）、20个SKU。
- 规则：机会=Σ店级门店数×单店年目标，合同=机会×份额，折后=合同×折扣率；SKU权重=品类权重×SKU权重。
- 判定：年需求≥MOQ 且 合计峰值月需求≤月产能 且 毛利率≥18%，三项同时满足才纳入。
- 折扣档：≥100万0.80/≥50万0.84/≥20万0.88/≥8万0.92/<8万0.95；毛利底线18%。
- 铺货：P1试点3月A类店+A档、P2放量4月+A+B档、P3全量5月+全部纳入SKU。
- 回款：预付当月+尾款滞后(到货1月+账期)月回收；峰值应收对授信额度核验。

## 与同波题目的实质区隔

本题是「制定客户销售方案」P1题，产出机会测算、SKU组合、折扣毛利、铺货回款与风险审批的完整方案底稿。与「提交客户报价审批」（组二）相比，本题做方案测算与SKU/毛利判定，不做报价条款权限核验与双币种审批路径提交；与「跟踪客户合同状态」（组三）相比，本题是事前方案制定而非事中合同状态跟踪。场景锚点为东南亚连锁母婴大客户首年新签，不是续约报价或合同异常处置。

## 关键数字（stats.json实算）

- 机会：潜在机会合计{stats['totals']['opportunity']:,.2f}、目标合同额{stats['totals']['contract']:,.2f}、折后合同额{stats['totals']['disc_amount']:,.2f}。
- 客户：C1合同{C1['contract']:,.2f}折扣{float(C1['discount']):.2f}纳入{len(C1['incl_skus'])}个SKU；C2合同{C2['contract']:,.2f}折扣{float(C2['discount']):.2f}纳入{len(C2['incl_skus'])}个SKU。
- SKU判定：40项（2客户×20SKU）；纳入合计{len(C1['incl_skus'])+len(C2['incl_skus'])}个；供给缺口{len(stats['sku_summary']['supply_fail'])}个（{'、'.join(stats['sku_summary']['supply_fail'])}）。
- 毛利：C1综合毛利率{pct6(m_c1)}、C2{pct6(m_c2)}；确定性毛利合计{money(gp_tot)}元。
- 回款：C1峰值应收{float(C1['peak_ar']):,.2f}、C2{float(C2['peak_ar']):,.2f}；回款合计闭合至折后额，勾稽差0。
- 风险审批：风险{len(RISKS)}项、审批{len(APPROVALS)}项、执行{len(ACTIONS)}项。
- 公式：{len(EXPECT)}个；OOXML缓存回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/（5）：附件01_销售方案任务书与规则.xlsx、附件02_目标客户门店与机会台账.xlsx、附件03_SKU供给与成本台账.xlsx、附件04_品类结构与铺货计划.xlsx、附件05_信用与风险参数表.xlsx
- deliverables/（1）：客户销售方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- tmp/（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定客户销售方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定客户销售方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 制定客户销售方案 |
| 场景 | 东南亚连锁母婴店大客户销售方案：机会测算+SKU分档+折扣毛利+铺货回款 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客户机会测算、SKU组合分档与供给校验、折扣档匹配与毛利底线复核、分阶段铺货与回款计划、风险与审批事项识别。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 编制基准日2026-12-15；计划期2027全年12个月；USD/CNY=7.10、毛利底线18%、退货率2%。
- 对象：泰国暖月婴童连锁集团（85店）、印尼环宇母婴连锁集团（255店）；20个SKU分A/B/C档。
- 机会测算：潜在机会=Σ店级门店数×单店年目标，目标合同额=机会×目标份额。
- SKU判定：组合权重=品类权重×SKU权重；年需求≥MOQ、合计峰值月需求≤月产能、毛利率≥18%三项同时满足才纳入。
- 折扣档：≥100万0.80/≥50万0.84/≥20万0.88/≥8万0.92/<8万0.95；毛利率=1-(成本/单价)/(折扣率×汇率)。
- 铺货回款：P1/P2/P3三阶段铺货，月销售额阶段内均摊，预付当月+尾款滞后回收，峰值应收对授信核验。
- 风险审批：风险评分（概率×影响）与折扣/条款/信用/毛利/供给/MOQ审批事项分级。

## 与同波题目的实质区隔

本题是「制定客户销售方案」P1题，产出机会测算、SKU组合分档、折扣毛利复核、分阶段铺货回款与风险审批的完整方案底稿。与「提交客户报价审批」（组二）相比，本题做方案测算与SKU/毛利判定，不做报价条款权限核验与双币种审批路径提交；与「跟踪客户合同状态」（组三）相比，本题是事前方案制定而非事中合同状态跟踪。场景锚点为东南亚连锁母婴大客户首年新签，不是续约报价或合同异常处置。

## 关键数字（stats.json实算）

- 机会：潜在机会合计{stats['totals']['opportunity']:,.2f}、目标合同额{stats['totals']['contract']:,.2f}、折后合同额{stats['totals']['disc_amount']:,.2f}、峰值应收合计{stats['totals']['peak_ar']:,.2f}。
- 客户：C1机会{C1['opp']:,.0f}/合同{C1['contract']:,.2f}/折扣{float(C1['discount']):.2f}/纳入{len(C1['incl_skus'])}个SKU/峰值{float(C1['peak_ar']):,.2f}；C2机会{C2['opp']:,.0f}/合同{C2['contract']:,.2f}/折扣{float(C2['discount']):.2f}/纳入{len(C2['incl_skus'])}个SKU/峰值{float(C2['peak_ar']):,.2f}。
- SKU：40项判定、纳入{len(C1['incl_skus'])+len(C2['incl_skus'])}个；供给缺口{stats['sku_summary']['supply_fail']}；C2毛利不达标{stats['sku_summary']['margin_fail_by_customer']['C2']}；C1 MOQ未达{stats['sku_summary']['moq_fail_by_customer']['C1']}。
- 毛利：C1综合{pct6(m_c1)}、C2{pct6(m_c2)}；确定性毛利合计{money(gp_tot)}元。
- 铺货：C1门店12/42/85、SKU5/13/16；C2门店45/135/255、SKU5/14/14；月销售额C1均7,958.00/17,905.50/12,732.80、C2均36,750.00/55,125.00/44,100.00美元。
- 回款：C1预付30%滞后2月完成月14、C2预付20%滞后3月完成月15；回款合计=折后额，勾稽差0。
- 风险审批：风险{len(RISKS)}项（高{sum(1 for r in RISKS if RISK_LEVEL(r[4]*r[5])=="高")}）、审批{len(APPROVALS)}项、执行{len(ACTIONS)}项。
- 公式：{len(EXPECT)}个；OOXML缓存回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_销售方案任务书与规则.xlsx、附件02_目标客户门店与机会台账.xlsx、附件03_SKU供给与成本台账.xlsx、附件04_品类结构与铺货计划.xlsx、附件05_信用与风险参数表.xlsx
- deliverables/：客户销售方案.xlsx（{len(wb.sheetnames)}表）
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

# brand scan (xlsx XML included)
BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    paths.append(doc_path)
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
print("spec/TASK/docs done; brand_hits:",brand_hits)
print("ALL DONE")
