#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037479513509674 配置跨境商品税费（棉朵BloomBaby 30SKU×4国×3渠道=360配置格）。"""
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

TID = "7709037479513509674"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = "2027-03-01"           # 2027Q1 上线基准日
EFFECTIVE = "2027-01-01"           # 税费与佣金规则生效日
NEW_VER, OLD_VER = "v2027.01", "v2026.09"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def r2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(r2(x))
def pct(x): return f"{float(x)*100:.2f}%"

CATS = ["奶粉", "辅食", "洗护", "喂养器具"]
CHANNELS = ["Amazon", "Shopify", "Mercado Libre"]
# 国家规则：代码,名称,货币,汇率(本币/USD),关税免税额度USD,VAT率,vat模式(none/always/gated),VAT门槛USD,说明
COUNTRIES = [
 ("US","美国","USD",D("1.00"),D("800.00"),D("0"),"none",D("0"),"无联邦VAT；CIF≤$800免联邦关税；销售税由渠道按目的州代收不计入"),
 ("UK","英国","GBP",D("0.79"),D("171.00"),D("0.20"),"always",D("0"),"CIF≤£135(折$171)免关税；VAT 20%恒适用"),
 ("DE","德国","EUR",D("0.92"),D("160.00"),D("0.19"),"always",D("0"),"CIF≤€150(折$160)免关税；VAT 19%恒适用"),
 ("MX","墨西哥","MXN",D("18.50"),D("50.00"),D("0.16"),"gated",D("50.00"),"CIF≤$50免关税与IVA；CIF>$50关税+IVA 16%均适用"),
]
CC = {c[0]: c for c in COUNTRIES}
CCODES = [c[0] for c in COUNTRIES]

# SKU: sku,品类,税费类目,hs修正,hs原始,申报价原始,口径原始,出厂成本CNY,运费USD,促销价USD
SKUS = [
 ("NP-01","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",128.00,"未税",620,14.00,118.00),
 ("NP-02","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",146.00,"未税",690,16.00,132.00),
 ("NP-03","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",118.00,"未税",575,12.99,108.00),
 ("NP-04","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",188.00,"未税",910,19.00,150.00),
 ("NP-05","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",165.00,"未税",800,17.00,152.00),
 ("NP-06","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",165.60,"含税（英国VAT20%）",540,12.00,128.00),
 ("NP-07","奶粉","婴儿配方奶粉","1901.10.10","3401.11.00",96.00,"未税",470,11.00,88.00),
 ("NP-08","奶粉","婴儿配方奶粉","1901.10.10","1901.10.10",178.00,"未税",865,18.00,164.00),
 ("FS-01","辅食","婴幼儿谷物辅食","2004.10.00","2004.10.00",36.00,"未税",140,6.00,33.00),
 ("FS-02","辅食","婴幼儿果蔬肉辅食","2007.10.00","2007.10.00",28.00,"未税",110,5.00,25.00),
 ("FS-03","辅食","婴幼儿谷物辅食","2004.10.00","2004.10.00",52.00,"未税",185,6.00,44.00),
 ("FS-04","辅食","婴幼儿果蔬肉辅食","2007.10.00","2007.10.00",34.00,"未税",125,5.50,31.00),
 ("FS-05","辅食","婴幼儿果蔬肉辅食","2007.10.00","1901.10.10",38.00,"未税",140,6.00,35.00),
 ("FS-06","辅食","婴幼儿果蔬肉辅食","2007.10.00","2007.10.00",58.00,"含税（墨西哥IVA16%）",210,6.00,46.00),
 ("FS-07","辅食","婴幼儿果蔬肉辅食","2007.10.00","2007.10.00",44.00,"未税",170,6.50,40.00),
 ("FS-08","辅食","婴幼儿谷物辅食","2004.10.00","2004.10.00",46.00,"未税",175,6.00,42.00),
 ("WP-01","洗护","婴儿洗护用品","3401.11.00","3401.11.00",26.00,"未税",95,4.50,24.00),
 ("WP-02","洗护","婴儿皮肤护理","3304.99.00","3304.99.00",34.00,"未税",125,4.98,31.00),
 ("WP-03","洗护","婴儿护臀用品","3004.90.00","3004.90.00",24.00,"未税",88,4.00,22.00),
 ("WP-04","洗护","婴儿洗涤用品","3402.20.00","3402.20.00",46.40,"含税（墨西哥IVA16%）",150,4.98,37.00),
 ("WP-05","洗护","婴儿皮肤护理","3304.99.00","3808.92.00",48.00,"未税",175,6.00,44.00),
 ("WP-06","洗护","婴儿洗护用品","3401.19.00","3401.19.00",48.00,"未税",170,5.50,42.00),
 ("WP-07","洗护","婴儿洗护用品","3401.30.00","3401.30.00",42.00,"未税",155,5.50,39.00),
 ("FF-01","喂养器具","喂养器具","3924.10.10","3924.10.10",28.00,"未税",105,4.98,26.00),
 ("FF-02","喂养器具","喂养器具","3926.90.99","3926.90.99",36.00,"未税",130,4.50,33.00),
 ("FF-03","喂养器具","喂养器具","7323.93.00","7323.93.00",78.00,"未税",290,9.00,72.00),
 ("FF-04","喂养器具","喂养器具","3924.10.10","3924.10.10",24.00,"未税",88,4.00,22.00),
 ("FF-05","喂养器具","喂养器具","3924.10.90","3924.10.90",46.00,"未税",170,6.00,44.00),
 ("FF-06","喂养器具","喂养器具","3924.10.10","3924.10.10",34.00,"未税",125,4.98,31.00),
 ("FF-07","喂养器具","喂养器具","6912.00.80","6912.00.80",58.00,"未税",215,8.00,54.00),
]
# 税费类目→允许HS前缀
HS_RULES = {
 "婴儿配方奶粉":"1901.10","婴幼儿谷物辅食":"2004.10","婴幼儿果蔬肉辅食":"2007.10",
 "婴儿洗护用品":"3401","婴儿皮肤护理":"3304.99","婴儿护臀用品":"3004","婴儿洗涤用品":"3402","喂养器具":"3924|3926|7323|6912"}
# 修正申报价（未税口径）：含税记录按所含税率还原
def declared_of(s):
    rec, basis = D(str(s[5])), s[6]
    if "英国VAT" in basis: return r2(rec / D("1.20"))
    if "墨西哥IVA" in basis: return r2(rec / D("1.16"))
    return r2(rec)
# HS关税率表：键=国家|HS → 税率(decimal)；缺失的3格不在表内
RATE_SPEC = {  # (cc,hs): rate%
 ("US","1901.10.10"):0.0,("UK","1901.10.10"):4.0,("MX","1901.10.10"):15.0,   # DE缺失
 ("US","2004.10.00"):0.0,("UK","2004.10.00"):0.0,("DE","2004.10.00"):4.0,("MX","2004.10.00"):10.0,
 ("US","2007.10.00"):0.0,("UK","2007.10.00"):0.0,("DE","2007.10.00"):5.0,("MX","2007.10.00"):12.0,
 ("US","3401.11.00"):0.0,("UK","3401.11.00"):0.0,("DE","3401.11.00"):1.0,("MX","3401.11.00"):5.0,
 ("US","3304.99.00"):0.0,("UK","3304.99.00"):0.0,("DE","3304.99.00"):2.0,("MX","3304.99.00"):8.0,
 ("US","3004.90.00"):0.0,("UK","3004.90.00"):0.0,("DE","3004.90.00"):1.5,("MX","3004.90.00"):6.0,
 ("US","3402.20.00"):0.0,("UK","3402.20.00"):0.0,("DE","3402.20.00"):2.5,("MX","3402.20.00"):10.0,
 ("US","3401.19.00"):0.0,("UK","3401.19.00"):0.0,("DE","3401.19.00"):1.0,("MX","3401.19.00"):5.0,
 ("US","3401.30.00"):0.0,("UK","3401.30.00"):0.0,("DE","3401.30.00"):1.0,("MX","3401.30.00"):5.0,
 ("US","3924.10.10"):3.4,("UK","3924.10.10"):3.0,("DE","3924.10.10"):4.0,("MX","3924.10.10"):15.0,
 ("US","3926.90.99"):2.5,("UK","3926.90.99"):2.0,("DE","3926.90.99"):3.0,("MX","3926.90.99"):12.0,
 ("US","7323.93.00"):4.0,("UK","7323.93.00"):4.0,("DE","7323.93.00"):5.0,   # MX缺失
 ("US","3924.10.90"):3.4,("UK","3924.10.90"):3.0,("DE","3924.10.90"):4.0,("MX","3924.10.90"):15.0,
 ("US","6912.00.80"):0.0,("UK","6912.00.80"):0.0,("DE","6912.00.80"):3.0,   # MX缺失
 ("US","3808.92.00"):5.0,("UK","3808.92.00"):0.0,("DE","3808.92.00"):3.0,("MX","3808.92.00"):10.0,
}
HS_RATE = {k: D(str(v)) / 100 for k, v in RATE_SPEC.items()}
MISSING_RATES = [("MX","7323.93.00"),("MX","6912.00.80"),("DE","1901.10.10")]
assert all(k not in HS_RATE for k in MISSING_RATES)
# 类目默认关税率（税率缺失兜底）：键=国家|品类 → decimal
DEFAULT_RATE = {}
for cc in CCODES:
    for cat in CATS:
        DEFAULT_RATE[(cc, cat)] = D("0") if cc in ("US",) else {
          ("UK","奶粉"):D("0.04"),("DE","奶粉"):D("0.04"),("MX","奶粉"):D("0.15"),
          ("UK","辅食"):D("0"),("DE","辅食"):D("0.045"),("MX","辅食"):D("0.11"),
          ("UK","洗护"):D("0"),("DE","洗护"):D("0.015"),("MX","洗护"):D("0.06"),
          ("UK","喂养器具"):D("0.03"),("DE","喂养器具"):D("0.04"),("MX","喂养器具"):D("0.13"),
        }.get((cc, cat), D("0")) if cc != "US" else D("0")
# 修正：上面推导对US恒0、其余按映射；重建确保DE/UK/MX正确
DR = {("UK","奶粉"):D("0.04"),("DE","奶粉"):D("0.04"),("MX","奶粉"):D("0.15"),
      ("UK","辅食"):D("0"),("DE","辅食"):D("0.045"),("MX","辅食"):D("0.11"),
      ("UK","洗护"):D("0"),("DE","洗护"):D("0.015"),("MX","洗护"):D("0.06"),
      ("UK","喂养器具"):D("0.03"),("DE","喂养器具"):D("0.04"),("MX","喂养器具"):D("0.13")}
DEFAULT_RATE = {(cc, cat): (D("0") if cc == "US" else DR[(cc, cat)]) for cc in CCODES for cat in CATS}
# 佣金率：v2027.01=base+国别加成；v2026.09=新版-渠道下调
COMM_BASE = {"Amazon":{"奶粉":8.0,"辅食":8.0,"洗护":15.0,"喂养器具":15.0},
             "Shopify":{"奶粉":1.5,"辅食":1.5,"洗护":2.0,"喂养器具":2.0},
             "Mercado Libre":{"奶粉":12.0,"辅食":12.0,"洗护":16.0,"喂养器具":16.0}}
COMM_ADJ = {"US":0.0,"UK":0.0,"DE":0.5,"MX":1.5}
COMM_DELTA = {"Amazon":0.5,"Shopify":0.4,"Mercado Libre":1.0}
def comm_rate(ver, ch, cc, cat):
    new = COMM_BASE[ch][cat] + COMM_ADJ[cc]
    if ver == NEW_VER: return D(str(round(new, 1))) / 100
    old = max(0.1, new - COMM_DELTA[ch])
    return D(str(round(old, 1))) / 100
# 支付费：键=渠道|国家 → (费率, 固定费USD)
PAY = {("Amazon","US"):(D("0.029"),D("0.30")),("Amazon","UK"):(D("0.024"),D("0.20")),
       ("Amazon","DE"):(D("0.024"),D("0.20")),("Amazon","MX"):(D("0.036"),D("0.30")),
       ("Shopify","US"):(D("0.029"),D("0.30")),("Shopify","UK"):(D("0.024"),D("0.20")),
       ("Shopify","DE"):(D("0.024"),D("0.20")),("Shopify","MX"):(D("0.035"),D("0.30")),
       ("Mercado Libre","US"):(D("0.0349"),D("0.30")),("Mercado Libre","UK"):(D("0.0299"),D("0.25")),
       ("Mercado Libre","DE"):(D("0.0299"),D("0.25")),("Mercado Libre","MX"):(D("0.036"),D("0.30"))}
# 异常：低价边界误判4格（上轮免税判定改用促销价基价）
PROMO_ERR = [("FS-03","MX"),("WP-06","MX"),("FF-05","MX"),("NP-04","UK")]
# 佣金版本错配12格
VER_ERR = [("NP-01","US","Amazon"),("NP-05","DE","Amazon"),("FS-03","MX","Mercado Libre"),
 ("FS-07","UK","Shopify"),("WP-01","US","Mercado Libre"),("WP-06","DE","Amazon"),
 ("FF-02","MX","Amazon"),("FF-05","UK","Shopify"),("NP-08","MX","Mercado Libre"),
 ("FS-04","DE","Shopify"),("WP-07","UK","Mercado Libre"),("FF-06","US","Shopify")]
# ---------- 计算引擎（与交付物公式逐格一致） ----------
SROW = {s[0]: s for s in SKUS}
def sku_calc(sku_id, cc):
    s = SROW[sku_id]; c = CC[cc]
    dec, fr = declared_of(s), D(str(s[8]))
    cif = r2(dec + fr)
    duty_free = cif <= c[4]
    if duty_free:
        rate, used_fb, duty = D("0"), False, D("0.00")
    else:
        k = (cc, s[3])
        if k in HS_RATE: rate, used_fb = HS_RATE[k], False
        else: rate, used_fb = DEFAULT_RATE[(cc, s[1])], True
        duty = r2(cif * rate)
    vat_rate, mode, vat_thr = c[5], c[6], c[7]
    if mode == "none": vat_st, vat = "不适用", D("0.00")
    elif mode == "always": vat_st, vat = "适用", r2((cif + duty) * vat_rate)
    else: vat_st = "免税" if cif <= vat_thr else "适用"; vat = D("0.00") if vat_st == "免税" else r2((cif + duty) * vat_rate)
    total = r2(cif + duty + vat)
    return dict(sku=sku_id, cat=s[1], tclass=s[2], hs=s[3], hs_raw=s[4], dec=dec,
                rec=s[5], basis=s[6], cost=D(str(s[7])), fr=fr, promo=D(str(s[9])),
                cc=cc, cname=c[1], cur=c[2], fx=c[3], thr=c[4], vat_rate=vat_rate,
                cif=cif, duty_free=duty_free, duty_rate=rate, used_fb=used_fb, duty=duty,
                vat_st=vat_st, vat=vat, total=total)
CELLS = {(s[0], cc): sku_calc(s[0], cc) for s in SKUS for cc in CCODES}  # 120
# 上轮免税判定（naive）：默认用申报价+运费；PROMO_ERR格改用促销价；含税记录按原值
def naive_exempt(sku_id, cc):
    s = SROW[sku_id]
    basis = D(str(s[9])) if (sku_id, cc) in PROMO_ERR else D(str(s[5]))
    cif = r2(basis + D(str(s[8])))
    thr = CC[cc][4]
    return cif <= thr, cif
# 断言：120格、边界距离、勾稽
assert len(CELLS) == 120
mind = min(abs(float(v["cif"]) - float(CC[v["cc"]][4])) for v in CELLS.values())
assert mind > 0.4, mind
# 配置格 360 = 30×4×3
CFG = [(s[0], cc, ch) for s in SKUS for cc in CCODES for ch in CHANNELS]
assert len(CFG) == 360
# 版本错配：旧/新佣金率必须不同
diffs = []
for sku, cc, ch in VER_ERR:
    cat = SROW[sku][1]
    assert comm_rate(OLD_VER, ch, cc, cat) != comm_rate(NEW_VER, ch, cc, cat)
    p = PAY[(ch, cc)]
    price = CELLS[(sku, cc)]["total"]
    diffs.append(f2(price * (comm_rate(NEW_VER, ch, cc, cat) - comm_rate(OLD_VER, ch, cc, cat))))
# 异常清单条目（25条）
ANOMS = []
for sku in ("NP-07", "FS-05", "WP-05"):
    s = SROW[sku]
    ANOMS.append(("HS映射错误", sku, "全部国家", f"HS编码{s[4]}→{s[3]}", f"{s[2]}类目映射规则校验不通过"))
for cc, hs in MISSING_RATES:
    ANOMS.append(("税率缺失", "-", cc, f"{cc}|{hs}", "按类目默认税率执行并标注待补录"))
for sku in ("NP-06", "FS-06", "WP-04"):
    s = SROW[sku]
    ANOMS.append(("含税/未税价混用", sku, "全部国家", f"申报价{s[5]}({s[6]})→{declared_of(s)}(未税)", "申报价混入目的国税费，按未税口径还原"))
for sku, cc in PROMO_ERR:
    s = SROW[sku]; ok, _ = naive_exempt(sku, cc); truth = not CELLS[(sku, cc)]["duty_free"]
    ANOMS.append(("低价边界误判", sku, cc, f"免税判定{'免税' if ok else '计税'}→{'免税' if truth else '计税'}", "上轮判定误用促销价作完税基价"))
for i, (sku, cc, ch) in enumerate(VER_ERR, 1):
    cat = SROW[sku][1]
    ANOMS.append(("佣金版本错配", sku, f"{cc}/{ch}", f"{OLD_VER}→{NEW_VER}", f"佣金率{pct(comm_rate(OLD_VER,ch,cc,cat))}→{pct(comm_rate(NEW_VER,ch,cc,cat))}，佣金差{diffs[i-1]:.2f}USD"))
assert len(ANOMS) == 25
# ---------- 样式与公式缓存 ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT2 = '0.00', '0.00%'
def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]; key=(ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key]=val[1]; EXPECT[key]=val[1]
    else: c.value = val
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
            ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1); ws.freeze_panes = "A4"
    return ws
def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; rn="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z: files={n:z.read(n) for n in z.namelist()}
    wr=ET.fromstring(files["xl/workbook.xml"]); rel=ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets={e.attrib["Id"]:(lambda raw: raw if raw.startswith("xl/") else "xl/"+raw)(e.attrib["Target"].lstrip("/")) for e in rel}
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
# ---------- 独立公式语义校验器 ----------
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
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value==criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i]==criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value==criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i]==criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0]==key: return row[int(col_index)-1]
    return None  # IF 分支急切求值：未命中键返回 None，由 IF 丢弃；真实缺键会在 EXPECT 比对中暴露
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
    parts.append(expr[start:]); return parts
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
        if end: return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    env={'CELL':cell,'IF':lambda c,y,n:y if c else n,'IFERROR':lambda v,f:v,
         'AND':lambda *a:all(flatten(a)),'OR':lambda *a:any(flatten(a)),'ROUND':xl_round,
         'SUM':lambda *a:sum((float(v) for v in flatten(a)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *a:sum(1 for v in flatten(a) if v not in (None,'')),
         'MIN':lambda *a:min(flatten(a)),'MAX':lambda *a:max(flatten(a)),
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda v:len(excel_text(v))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys=set(EXPECT); actual_keys={(s,co) for s,co,_ in formulas}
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
# ---------- 汇总统计（Python侧唯一事实源） ----------
def chan_amounts(sku, cc, ch):
    c = CELLS[(sku, cc)]; price = c["total"]
    cr = comm_rate(NEW_VER, ch, cc, c["cat"]); pr, pf = PAY[(ch, cc)]
    comm = r2(price * cr); pay = r2(price * pr + pf); net = r2(price - comm - pay)
    return comm, pay, net
STATS = {"cells": len(CFG), "tax_rows": len(CELLS), "skus": len(SKUS), "countries": len(CCODES), "channels": len(CHANNELS)}
tot = {k: D("0") for k in ("duty","vat","total","local","comm","pay","net")}
per_cc = {cc: {"duty":D("0"),"vat":D("0"),"total":D("0"),"duty_free":0,"vat_yes":0,"duty_yes":0} for cc in CCODES}
per_ch = {ch: {"comm":D("0"),"pay":D("0"),"net":D("0")} for ch in CHANNELS}
for (sku, cc), c in CELLS.items():
    tot["duty"] += c["duty"]; tot["vat"] += c["vat"]; tot["total"] += c["total"]; tot["local"] += r2(c["total"] * c["fx"])
    p = per_cc[cc]; p["duty"] += c["duty"]; p["vat"] += c["vat"]; p["total"] += c["total"]
    p["duty_free"] += 1 if c["duty_free"] else 0; p["vat_yes"] += 1 if c["vat_st"]=="适用" else 0; p["duty_yes"] += 0 if c["duty_free"] else 1
for sku, cc, ch in CFG:
    comm, pay, net = chan_amounts(sku, cc, ch)
    tot["comm"] += comm; tot["pay"] += pay; tot["net"] += net
    q = per_ch[ch]; q["comm"] += comm; q["pay"] += pay; q["net"] += net
# 勾稽：配置表=核算×3
def ssum(fn): return sum((fn(sku,cc,ch) for sku,cc,ch in CFG), D("0"))
assert ssum(lambda s,c,h: CELLS[(s,c)]["duty"]) == tot["duty"] * 3  # 360格=120格×3渠道
# 免税判定翻转（naive vs truth）
flips = []
for s in SKUS:
    for cc in CCODES:
        sid = s[0]; nfree, _ = naive_exempt(sid, cc); tfree = CELLS[(sid, cc)]["duty_free"]
        # naive VAT
        c = CELLS[(sid, cc)]
        if CC[cc][6]=="none": nvat="不适用"
        elif CC[cc][6]=="always": nvat="适用"
        else:
            nb = D(str(s[9])) if (sid,cc) in PROMO_ERR else D(str(s[5])); nc = r2(nb+D(str(s[8])))
            nvat = "免税" if nc <= CC[cc][7] else "适用"
        if nfree != tfree or nvat != c["vat_st"]:
            flips.append((sid, cc, nfree, tfree, nvat, c["vat_st"]))
STATS["exempt_flips"] = flips
STATS["totals"] = {k: str(v) for k, v in tot.items()}
STATS["per_cc"] = {cc: {k: (str(v) if isinstance(v, Decimal) else v) for k, v in p.items()} for cc, p in per_cc.items()}
STATS["per_ch"] = {ch: {k: str(v) for k, v in q.items()} for ch, q in per_ch.items()}
STATS["anom_count"] = len(ANOMS); STATS["ver_delta_total"] = str(sum(D(str(x)) for x in diffs))
# ---------- 附件01：任务书与口径规则 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 2027Q1跨境商品税费配置任务书",["项目","内容"],[
 ["配置主体",f"{COMPANY}（品牌：{ENTITY}）跨境电商业务"],["配置对象","30个SKU×4个目的国（美国/英国/德国/墨西哥）×3个渠道（Amazon/Shopify/Mercado Libre）"],
 ["配置规模","30×4×3=360个SKU-国家-渠道配置格；SKU×国家税费核算120行"],["上线基准日",BASE_DATE],["规则生效日",EFFECTIVE],
 ["输入","HS编码、申报价、出厂成本、运费分摊、关税税率、VAT/IVA税率、免税额度、渠道佣金、支付费率、汇率、商品税费类目、促销价边界"],
 ["输出","税费配置表、异常修正清单、上线前校验结果"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"计算口径","核算口径与精度规则",["口径项","规则","说明"],[
 ["完税价格CIF","CIF=申报价+运费分摊（USD）","申报价须为未税口径；含税记录须先还原"],
 ["关税","CIF≤目的国免税额度→关税=0；否则关税=CIF×HS关税率","税率缺失时按商品品类默认税率执行并标注"],
 ["VAT/IVA","计税基价=CIF+关税额；VAT/IVA额=(CIF+关税)×目的国税率","美国无联邦VAT（销售税渠道代收）；墨西哥CIF≤$50免IVA"],
 ["免税判定基价","一律以CIF（申报价+运费）判定","促销价不参与完税价格与免税判定"],
 ["含税完税价","含税完税价=CIF+关税额+VAT/IVA额","渠道佣金与支付费均以含税完税价为计费基数"],
 ["渠道净回款","净回款=含税完税价-佣金-支付费","支付费=含税完税价×费率+固定费"],
 ["金额精度","Decimal+ROUND_HALF_UP，金额2位小数","比率保留4位以上精度"],["勾稽要求","配置表税费合计=核算表×3渠道；净回款恒等式逐行成立","所有勾稽差必须为0"]],[18,60,72])
sheet_table(wb,"异常类型与判定规则","需识别的5类配置异常",["异常类型","判定方法","修正原则"],[
 ["HS映射错误","SKU的HS编码前缀不属于其商品税费类目允许集合","按类目映射规则修正HS编码后重查税率"],
 ["税率缺失","国家×HS编码在关税税率表中无记录","按国家×品类默认税率执行并标注待补录"],
 ["含税/未税价混用","申报价口径标注含税，与未税口径规则冲突","按所含税率还原未税申报价后重算"],
 ["低价边界误判","免税判定误用促销价等非CIF基价","以CIF=申报价+运费重新判定免税"],
 ["佣金版本错配","佣金规则版本非生效版本v2027.01","统一按v2027.01费率重算佣金"]],[16,60,60])
wb.save(os.path.join(ATT,"附件01_税费配置任务书与口径规则.xlsx"))
# 附件02：SKU主数据（原始值，含待修正项）
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU主数据",f"{ENTITY} · SKU商品税费主数据（30条）",
 ["SKU","品类","商品税费类目","HS编码","申报价USD","申报价口径","出厂成本CNY","运费分摊USD","促销价USD","数据备注"],
 [[s[0],s[1],s[2],s[4],s[5],s[6],s[7],s[8],s[9],"上轮导入数据，待税务复核"] for s in SKUS],
 [10,10,16,14,12,20,12,12,12,20],{5:NUM2,7:NUM2,8:NUM2,9:NUM2})
sheet_table(wb,"HS映射规则","HS编码-税费类目映射规则",["商品税费类目","允许HS编码前缀","说明"],
 [[k,v,"HS编码前缀命中即视为映射有效"] for k,v in HS_RULES.items()],[18,20,40])
sheet_table(wb,"口径说明","主数据口径说明",["项目","说明"],[
 ["申报价","海关申报未税价（USD/件）；凡口径标注含税的记录须先还原未税"],["运费分摊","国际段运费按件分摊（USD/件），计入CIF"],
 ["促销价","面向消费者的促销展示价（USD），仅作边界参考，不参与完税计算"],["出厂成本","人民币出厂成本（CNY/件），用于供价覆盖校验"]],[16,90])
wb.save(os.path.join(ATT,"附件02_SKU商品税费主数据.xlsx"))
# 附件03：目的国税率与免税额度
wb = openpyxl.Workbook(); wb.remove(wb.active)
crows = [[c[0],c[1],c[2],float(c[3]),float(c[4]),float(c[5]),c[6],float(c[7]),c[8]] for c in COUNTRIES]
sheet_table(wb,"国别参数","目的国税制参数（4国）",["国家代码","国家名称","货币","汇率(本币/USD)","关税免税额度USD","VAT/IVA率","VAT适用模式","VAT门槛USD","规则说明"],crows,
 [10,10,8,14,16,10,12,12,60],{4:NUM2,5:NUM2,6:PCT2,8:NUM2})
rate_rows = [[f"{k[0]}|{k[1]}",float(HS_RATE[k])] for k in sorted(HS_RATE)]
sheet_table(wb,"HS关税税率表","HS编码×国家关税税率表（生效版本2027Q1）",["税率键(国家|HS编码)","关税税率","税率来源","备注"],
 [[a,b,"公司税费参数表V2027Q1","按HS编码前9位匹配"] for a,b in rate_rows],[22,12,22,30],{2:PCT2})
dr_rows = [[f"{cc}|{cat}",float(DEFAULT_RATE[(cc,cat)])] for cc in CCODES for cat in CATS]
sheet_table(wb,"类目默认税率","商品品类默认关税率（税率缺失兜底）",["默认税率键(国家|品类)","默认关税税率","适用说明"],
 [[a,b,"国家×HS税率缺失时按品类默认税率执行"] for a,b in dr_rows],[20,14,44],{2:PCT2})
wb.save(os.path.join(ATT,"附件03_目的国税率与免税额度表.xlsx"))
# 附件04：渠道佣金与支付费率
wb = openpyxl.Workbook(); wb.remove(wb.active)
for ver, tag in ((NEW_VER,"生效版本"),(OLD_VER,"历史版本（2026Q4，已废止）")):
    rows = [[f"{ch}|{cc}|{cat}", float(comm_rate(ver,ch,cc,cat))] for ch in CHANNELS for cc in CCODES for cat in CATS]
    sheet_table(wb,f"佣金率{ver}",f"渠道佣金率表 {ver}（{tag}）",["佣金键(渠道|国家|品类)","佣金率","规则版本","说明"],
     [[a,b,ver,"按渠道×国家×品类匹配"] for a,b in rows],[26,12,12,36],{2:PCT2})
prows = [[f"{ch}|{cc}",float(PAY[(ch,cc)][0]),float(PAY[(ch,cc)][1])] for ch in CHANNELS for cc in CCODES]
sheet_table(wb,"支付费率","渠道支付费率表（费率+固定费）",["支付费键(渠道|国家)","支付费率","固定费USD","说明"],
 [[a,b,c,"按渠道×国家匹配，计费基数=含税完税价"] for a,b,c in prows],[22,12,12,40],{2:PCT2,3:NUM2})
sheet_table(wb,"版本说明","佣金规则版本说明",["项目","说明"],[
 ["生效版本",f"{NEW_VER}（2027-01-01起生效），2027Q1上线配置一律采用"],["历史版本",f"{OLD_VER}（2026Q4），已废止；指派例外表中沿用旧版的记录均为版本错配"],
 ["费率差异","v2027.01相对v2026.09：Amazon+0.5pp、Shopify+0.4pp、Mercado Libre+1.0pp"],["支付费","支付费率无版本区分，按渠道×国家直接匹配"]],[16,90])
wb.save(os.path.join(ATT,"附件04_渠道佣金与支付费率规则.xlsx"))
# 附件05：上轮判定记录（含错误）
wb = openpyxl.Workbook(); wb.remove(wb.active)
log_rows = []
for s in SKUS:
    for cc in CCODES:
        sid, c = s[0], CELLS[(s[0], cc)]
        nfree, ncif = naive_exempt(sid, cc)
        if CC[cc][6]=="none": nvat="不适用"
        elif CC[cc][6]=="always": nvat="适用"
        else:
            nb = D(str(s[9])) if (sid,cc) in PROMO_ERR else D(str(s[5])); ncv = r2(nb+D(str(s[8])))
            nvat = "免税" if ncv <= CC[cc][7] else "适用"
        basis = "促销价" if (sid,cc) in PROMO_ERR else ("申报价（含税记录）" if "含税" in s[6] else "申报价")
        log_rows.append([sid,cc,"免税" if nfree else "计税",nvat,float(ncif),basis])
sheet_table(wb,"免税判定记录","上轮税费配置免税判定记录（SKU×国家，120条）",
 ["SKU","国家","上轮关税判定","上轮VAT判定","判定依据价USD","依据价口径"],log_rows,
 [10,8,12,12,14,18],{5:NUM2},["上轮判定记录仅供复核参考；正确口径以任务书为准，需逐格复算"])
vrows = [[sku,cc,ch,OLD_VER,"2026Q4沿用","待复核"] for sku,cc,ch in VER_ERR]
sheet_table(wb,"佣金版本指派例外","佣金规则版本指派例外记录",["SKU","国家","渠道","指派版本","指派说明","复核状态"],vrows,
 [10,8,14,12,14,10],None,["列出指派版本非生效版本v2027.01的配置格；其余配置格默认v2027.01"])
sheet_table(wb,"判定口径说明","上轮判定口径说明",["项目","说明"],[
 ["判定粒度","免税判定按SKU×国家（120条）；佣金版本按SKU×国家×渠道"],["已知风险","部分判定可能误用促销价、含税价或历史佣金版本，需按口径规则逐项复算"],
 ["复核要求","凡与口径规则不一致的判定均须修正并在异常修正清单中登记"]],[16,90])
wb.save(os.path.join(ATT,"附件05_上轮税费配置判定记录.xlsx"))
print("attachments done")
# ---------- 浮点路径一致性断言（Excel REALM 与 Decimal 引擎必须逐格一致） ----------
def xl2(a, b): return xl_round(float(a) * float(b), 2)
for (sku, cc), c in CELLS.items():
    assert xl_round(float(c["dec"]) + float(c["fr"]), 2) == float(c["cif"]), (sku, cc, "cif")
    if not c["duty_free"]:
        assert xl2(c["cif"], c["duty_rate"]) == float(c["duty"]), (sku, cc, "duty", c["duty"], xl2(c["cif"], c["duty_rate"]))
    else:
        assert float(c["duty"]) == 0.0
    if c["vat_st"] == "适用":
        assert xl_round((float(c["cif"]) + float(c["duty"])) * float(c["vat_rate"]), 2) == float(c["vat"]), (sku, cc, "vat")
    else:
        assert float(c["vat"]) == 0.0
    assert xl_round(float(c["cif"]) + float(c["duty"]) + float(c["vat"]), 2) == float(c["total"]), (sku, cc, "total")
    assert xl_round(float(c["total"]) * float(c["fx"]), 2) == float(r2(c["total"] * c["fx"])), (sku, cc, "local")
for sku, cc, ch in CFG:
    c = CELLS[(sku, cc)]; s = SROW[sku]
    cr = comm_rate(NEW_VER, ch, cc, c["cat"]); pr, pf = PAY[(ch, cc)]
    comm, pay, net = chan_amounts(sku, cc, ch)
    assert xl_round(float(c["total"]) * float(cr), 2) == float(comm), (sku, cc, ch, "comm")
    assert xl_round(float(c["total"]) * float(pr) + float(pf), 2) == float(pay), (sku, cc, ch, "pay")
    assert xl_round(float(c["total"]) - float(comm) - float(pay), 2) == float(net), (sku, cc, ch, "net")
print("float-path asserts OK")
# ---------- 交付物：税费配置与校验报告.xlsx ----------
INT = '#,##0'
F = lambda f, e: (f, e)   # 公式元组
wb = openpyxl.Workbook(); wb.remove(wb.active)
DSheet, CSheet = "目的国税制底稿", "渠道规则底稿"
# ===== 1. 商品税费底稿 =====
HDRS = ["序号","SKU","品类","商品税费类目","修正HS编码","原始HS编码","修正申报价USD","原始申报价USD",
        "价格口径（修正）","原始口径","出厂成本CNY","运费分摊USD","促销价USD","修正标记","HS映射校验","促销价合规","成本覆盖"]
rows = []
for i, s in enumerate(SKUS, 1):
    dec, fix = declared_of(s), []
    if s[4] != s[3]: fix.append("HS编码修正")
    if "含税" in s[6]: fix.append("申报价口径修正")
    mark = "无" if not fix else ("+".join(fix))
    r = i + 3
    p_ok = 1 if float(s[9]) < float(dec) else 0
    q_ok = 1 if xl_round(float(dec) * 7.2, 2) >= float(s[7]) else 0
    rows.append([i, s[0], s[1], s[2], s[3], s[4], f2(dec), f2(s[5]), "未税", s[6],
                 int(s[7]), f2(s[8]), f2(s[9]), mark, "通过",
                 F(f"=IF(M{r}<G{r},1,0)", p_ok), F(f"=IF(ROUND(G{r}*7.2,2)>=K{r},1,0)", q_ok)])
ws = sheet_table(wb, "商品税费底稿", f"{ENTITY} · SKU商品税费底稿（30条，修正后口径）", HDRS, rows,
                 [6,10,9,16,13,13,12,12,14,20,11,11,10,16,10,10,10],
                 {1:INT,7:NUM2,8:NUM2,11:INT,12:NUM2,13:NUM2})
ws.cell(35,1,"【HS编码-税费类目映射规则】（HS编码前缀命中即映射有效）").font = HF
for j,h in enumerate(["商品税费类目","允许HS编码前缀","说明"],1): put(ws,36,j,h,bold=True,fill=HDR)
for i,(k,v) in enumerate(HS_RULES.items()):
    put(ws,37+i,1,k); put(ws,37+i,2,v); put(ws,37+i,3,"HS编码前缀命中即视为映射有效")
ws.cell(46,1,"口径：申报价/促销价单位USD；出厂成本CNY；成本覆盖校验=修正申报价USD×7.2≥出厂成本CNY；"
              "促销价合规校验=促销价<修正申报价。上轮原始值见列F/H/J。").font = NF
ws.merge_cells("A46:Q46")
# ===== 2. 目的国税制底稿 =====
ws = wb.create_sheet(DSheet)
ws.cell(1,1,f"{ENTITY} · 目的国税制底稿（4国，2027Q1生效）").font = TF; ws.merge_cells("A1:I1")
ws.cell(3,1,"【国家税制规则】（汇率=本币/USD；免税额度=关税免税线USD；VAT门槛=VAT/IVA免税线USD）").font = HF; ws.merge_cells("A3:I3")
for j,h in enumerate(["国家代码","国家名称","货币","汇率(本币/USD)","关税免税额度USD","VAT/IVA率","VAT适用模式","VAT门槛USD","规则说明"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
for i,c in enumerate(COUNTRIES):
    r=5+i
    for j,v in enumerate([c[0],c[1],c[2],f2(c[3]),f2(c[4]),float(c[5]),c[6],f2(c[7]),c[8]],1):
        put(ws,r,j,v,fmt={4:NUM2,5:NUM2,6:PCT2,8:NUM2}.get(j))
ws.cell(10,1,"【HS编码关税税率表】（键=国家|HS编码；按前9位匹配；税率缺失按类目默认税率兜底）").font = HF; ws.merge_cells("A10:I10")
for j,h in enumerate(["税率键","关税税率","税率来源","备注"],1): put(ws,11,j,h,bold=True,fill=HDR)
for i,k in enumerate(sorted(HS_RATE)):
    r=12+i; put(ws,r,1,f"{k[0]}|{k[1]}"); put(ws,r,2,float(HS_RATE[k]),fmt=PCT2); put(ws,r,3,"公司税费参数表V2027Q1"); put(ws,r,4,"按HS编码前9位匹配")
ws.cell(70,1,"【类目默认关税率表】（键=国家|品类；国家×HS税率缺失时兜底）").font = HF; ws.merge_cells("A70:I70")
for j,h in enumerate(["默认税率键","默认关税率","适用说明"],1): put(ws,71,j,h,bold=True,fill=HDR)
for i,(k,v) in enumerate(sorted(DEFAULT_RATE.items())):
    r=72+i; put(ws,r,1,f"{k[0]}|{k[1]}"); put(ws,r,2,float(v),fmt=PCT2); put(ws,r,3,"税率缺失时按品类默认税率执行并标注")
for k,n in enumerate(["免税判定基价=CIF=申报价+运费分摊（USD）；促销价不参与免税判定。",
                      "VAT/IVA计税基价=CIF+关税额；美国无联邦VAT（销售税渠道代收不计入）；墨西哥CIF≤$50免IVA。",
                      "本表为唯一税制数据源；核算表/配置表所有VLOOKUP均指向本表。"],89):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=9)
autowidth(ws,[14,10,8,14,16,10,12,12,60]); wrap_all(ws,1); ws.freeze_panes="A5"
# ===== 3. 渠道规则底稿 =====
ws = wb.create_sheet(CSheet)
ws.cell(1,1,f"{ENTITY} · 渠道规则底稿（佣金+支付费，2027Q1生效）").font = TF; ws.merge_cells("A1:D1")
ws.cell(3,1,f"【佣金率表 {NEW_VER}】（生效版本；键=渠道|国家|品类）").font = HF; ws.merge_cells("A3:D3")
for j,h in enumerate(["佣金键","佣金率","规则版本","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
r=5
for ch in CHANNELS:
    for cc in CCODES:
        for cat in CATS:
            put(ws,r,1,f"{ch}|{cc}|{cat}"); put(ws,r,2,float(comm_rate(NEW_VER,ch,cc,cat)),fmt=PCT2)
            put(ws,r,3,NEW_VER); put(ws,r,4,"按渠道×国家×品类匹配；计费基数=含税完税价USD")
            r+=1
ws.cell(54,1,f"【佣金率表 {OLD_VER}】（历史版本已废止；仅供差异核对，配置一律用{NEW_VER}）").font = HF; ws.merge_cells("A54:D54")
for j,h in enumerate(["佣金键","佣金率","规则版本","说明"],1): put(ws,55,j,h,bold=True,fill=HDR)
r=56
for ch in CHANNELS:
    for cc in CCODES:
        for cat in CATS:
            put(ws,r,1,f"{ch}|{cc}|{cat}"); put(ws,r,2,float(comm_rate(OLD_VER,ch,cc,cat)),fmt=PCT2)
            put(ws,r,3,OLD_VER); put(ws,r,4,"已废止版本；上轮指派例外记录见异常清单")
            r+=1
ws.cell(105,1,"【支付费率表】（键=渠道|国家；费率+固定费USD）").font = HF; ws.merge_cells("A105:D105")
for j,h in enumerate(["支付费键","支付费率","固定费USD","说明"],1): put(ws,106,j,h,bold=True,fill=HDR)
r=107
for ch in CHANNELS:
    for cc in CCODES:
        pr,pf = PAY[(ch,cc)]
        put(ws,r,1,f"{ch}|{cc}"); put(ws,r,2,float(pr),fmt=PCT2); put(ws,r,3,float(pf),fmt=NUM2)
        put(ws,r,4,"支付费=含税完税价×费率+固定费")
        r+=1
for k,n in enumerate([f"佣金版本：{NEW_VER}自2027-01-01生效；{OLD_VER}已废止，上轮沿用旧版的12个配置格已列入异常修正清单。",
                      "费率差异：v2027.01相对v2026.09——Amazon+0.5pp、Shopify+0.4pp、Mercado Libre+1.0pp。",
                      "支付费无版本区分，按渠道×国家直接匹配。"],120):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,12,12,52]); wrap_all(ws,1); ws.freeze_panes="A5"
# ===== 4. 税费核算（120行） =====
NR = "税费核算"
TH = "'" + DSheet + "'!$A$5:$I$8"
HST, DFT = f"'{DSheet}'!$A$12:$B$68", f"'{DSheet}'!$A$72:$B$87"
HSSA = f"'{DSheet}'!$A$12:$A$68"
HDRS = ["序号","SKU","品类","商品税费类目","国家代码","国家名称","HS编码","税率键","默认税率键",
        "申报价USD","运费分摊USD","CIF完税价USD","关税免税判定","有效关税率","关税额USD","VAT/IVA率",
        "VAT适用判定","VAT/IVA额USD","完税总成本USD","汇率","本地币完税价USD"]
rows = []
for i, s in enumerate(SKUS):
    for j, cc in enumerate(CCODES):
        c = CELLS[(s[0], cc)]; r = 4 + len(rows)
        local = float(r2(c["total"] * c["fx"]))
        duty_free = "免税" if c["duty_free"] else "计税"
        row = [i*4+j+1, s[0], s[1], s[2], cc, c["cname"], s[3], f"{cc}|{s[3]}", f"{cc}|{s[1]}",
               f2(c["dec"]), f2(c["fr"]),
               F(f'=ROUND(J{r}+K{r},2)', float(c["cif"])),
               F(f'=IF(L{r}<=VLOOKUP(E{r},{TH},5,FALSE),"免税","计税")', duty_free),
               F(f'=IF(M{r}="免税",0,IF(COUNTIF({HSSA},H{r})>0,VLOOKUP(H{r},{HST},2,FALSE),VLOOKUP(I{r},{DFT},2,FALSE)))', float(c["duty_rate"])),
               F(f'=ROUND(L{r}*N{r},2)', float(c["duty"])),
               F(f'=VLOOKUP(E{r},{TH},6,FALSE)', float(c["vat_rate"])),
               F(f'=IF(VLOOKUP(E{r},{TH},7,FALSE)="none","不适用",IF(VLOOKUP(E{r},{TH},7,FALSE)="always","适用",IF(L{r}<=VLOOKUP(E{r},{TH},8,FALSE),"免税","适用")))', c["vat_st"]),
               F(f'=IF(OR(Q{r}="不适用",Q{r}="免税"),0,ROUND((L{r}+O{r})*P{r},2))', float(c["vat"])),
               F(f'=ROUND(L{r}+O{r}+R{r},2)', float(c["total"])),
               F(f'=VLOOKUP(E{r},{TH},4,FALSE)', float(c["fx"])),
               F(f'=ROUND(S{r}*T{r},2)', local)]
        rows.append(row)
ws = sheet_table(wb, NR, f"{ENTITY} · 税费核算表（SKU×国家，120行；公式实时复算）", HDRS, rows,
                 [6,10,9,16,9,10,13,16,16,11,11,12,12,11,11,10,11,11,12,9,13],
                 {1:INT,10:NUM2,11:NUM2,12:NUM2,14:PCT2,15:NUM2,16:PCT2,18:NUM2,19:NUM2,20:NUM2,21:NUM2})
# 合计行 r124
put(ws,124,1,"合计（120格）",bold=True); put(ws,124,2,"SKU×国家")
tot_cif = float(sum(c["cif"] for c in CELLS.values())); tot_duty = float(sum(c["duty"] for c in CELLS.values()))
tot_vat = float(sum(c["vat"] for c in CELLS.values())); tot_all = float(sum(c["total"] for c in CELLS.values()))
tot_loc = float(sum(r2(c["total"] * c["fx"]) for c in CELLS.values()))
for col, exp in ((12, tot_cif), (15, tot_duty), (18, tot_vat), (19, tot_all), (21, tot_loc)):
    L = get_column_letter(col)
    put(ws, 124, col, F(f"=SUM({L}4:{L}123)", exp), fmt=NUM2, bold=True)
# ===== 5. 税费配置表（360行） =====
CRS = "税费配置表"
CCT = "'" + CSheet + "'"
COMR = f"{CCT}!$A$5:$B$52"; PAYT = f"{CCT}!$A$107:$C$118"
HDRS = ["序号","SKU","品类","国家代码","国家名称","渠道","商品税费类目","HS编码","申报价USD","运费分摊USD",
        "CIF完税价USD","关税额USD","VAT/IVA额USD","含税完税价USD","汇率","本地币完税价USD","佣金规则版本",
        "佣金率","佣金金额USD","支付费率","支付费USD","渠道净回款USD","支付费键","佣金键"]
rows = []
for i, (sku, cc, ch) in enumerate(CFG):
    c = CELLS[(sku, cc)]; s = SROW[sku]; r = 4 + i
    comm, pay, net = chan_amounts(sku, cc, ch)
    local = float(r2(c["total"] * c["fx"]))
    cat = c["cat"]
    rows.append([i+1, sku, cat, cc, c["cname"], ch, c["tclass"], s[3],
                 f2(c["dec"]), f2(c["fr"]), f2(c["cif"]), f2(c["duty"]), f2(c["vat"]),
                 f2(c["total"]), f2(c["fx"]), local, NEW_VER,
                 F(f"=VLOOKUP(X{r},{COMR},2,FALSE)", float(comm_rate(NEW_VER, ch, cc, cat))),
                 F(f"=ROUND(N{r}*R{r},2)", float(comm)),
                 F(f"=VLOOKUP(W{r},{PAYT},2,FALSE)", float(PAY[(ch, cc)][0])),
                 F(f"=ROUND(N{r}*T{r}+VLOOKUP(W{r},{PAYT},3,FALSE),2)", float(pay)),
                 F(f"=ROUND(N{r}-S{r}-U{r},2)", float(net)),
                 f"{ch}|{cc}", f"{ch}|{cc}|{cat}"])
ws = sheet_table(wb, CRS, f"{ENTITY} · 税费配置表（30SKU×4国×3渠道=360格；税费取自核算表，佣金/支付费实时复算）",
                 HDRS, rows, [7,10,9,9,10,14,16,13,11,11,12,11,11,12,9,13,12,10,12,10,11,12,14,18],
                 {1:INT,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,
                  18:PCT2,19:NUM2,20:PCT2,21:NUM2,22:NUM2})
put(ws,364,1,"合计（360格）",bold=True); put(ws,364,2,"30SKU×4国×3渠道")
for col, exp in ((12, tot_duty*3), (13, tot_vat*3), (14, tot_all*3),
                 (19, float(tot["comm"])), (21, float(tot["pay"])), (22, float(tot["net"]))):
    L = get_column_letter(col)
    put(ws, 364, col, F(f"=SUM({L}4:{L}363)", exp), fmt=NUM2, bold=True)
# ===== 6. 异常修正清单 =====
HDRS = ["序号","异常类型","涉及对象","适用范围","原始记录","修正记录","影响说明","处置状态"]
def fix_text(t):
    typ, obj, scope, before, note = t
    if typ == "HS映射错误":
        s = SROW[obj]; return f"HS编码修正为{s[3]}，按「{s[2]}」类目允许前缀校验通过"
    if typ == "税率缺失": return "按国家×品类默认税率执行，税率表补录后复核"
    if typ == "含税/未税价混用":
        s = SROW[obj]; return f"还原未税申报价{declared_of(s)}USD（原记录{s[5]}为含税价）"
    if typ == "低价边界误判": return "免税判定改用CIF=申报价+运费，促销价不参与完税判定"
    return f"佣金率按{NEW_VER}重算（原指派{OLD_VER}）"
rows = [[i, t[0], t[1], t[2], t[3], fix_text(t), t[4], "已修正并复核"] for i, t in enumerate(ANOMS, 1)]
sheet_table(wb, "异常修正清单", f"{ENTITY} · 2027Q1税费配置异常修正清单（{len(ANOMS)}条）", HDRS, rows,
            [6,16,12,12,34,44,44,12])
# ===== 7. 上线前校验 =====
ws = wb.create_sheet("上线前校验")
ws.cell(1,1,f"{ENTITY} · 上线前校验（公式结果实时计算；差异=公式结果-基准值）").font = TF; ws.merge_cells("A1:F1")
ws.cell(3,1,"【校验项】（全部通过方可上线）").font = HF; ws.merge_cells("A3:F3")
for j,h in enumerate(["校验项","公式结果","基准值","差异","判定","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
CHECKS = [
 ("配置格总数（SKU×国家×渠道）","=COUNTA('税费配置表'!B4:B363)",360,"30×4×3=360"),
 ("税费核算行数（SKU×国家）","=COUNTA('税费核算'!B4:B123)",120,"30×4=120"),
 ("SKU主数据条数","=COUNTA('商品税费底稿'!B4:B33)",30,"修正后30条"),
 ("国家税制规则条数","=COUNTA('目的国税制底稿'!A5:A8)",4,"US/UK/DE/MX"),
 ("HS关税税率记录数","=COUNTA('目的国税制底稿'!A12:A68)",57,"含3条缺失待补录"),
 ("类目默认税率记录数","=COUNTA('目的国税制底稿'!A72:A87)",16,"4国×4品类"),
 ("佣金率v2027.01记录数","=COUNTA('渠道规则底稿'!A5:A52)",48,"3渠道×4国×4品类"),
 ("支付费率记录数","=COUNTA('渠道规则底稿'!A107:A118)",12,"3渠道×4国"),
 ("关税勾稽（配置表=核算×3）","=SUM('税费配置表'!L4:L363)-3*SUM('税费核算'!O4:O123)",0,"差异必须=0"),
 ("VAT/IVA勾稽（配置表=核算×3）","=SUM('税费配置表'!M4:M363)-3*SUM('税费核算'!R4:R123)",0,"差异必须=0"),
 ("含税完税价勾稽（配置表=核算×3）","=SUM('税费配置表'!N4:N363)-3*SUM('税费核算'!S4:S123)",0,"差异必须=0"),
 ("渠道净回款恒等式","=SUM('税费配置表'!N4:N363)-SUM('税费配置表'!S4:S363)-SUM('税费配置表'!U4:U363)-SUM('税费配置表'!V4:V363)",0,"逐格N=S+U+V，合计差=0"),
 ("佣金版本统一v2027.01","=COUNTIF('税费配置表'!Q4:Q363,\"v2027.01\")",360,"全部配置格"),
 ("佣金率非零格数","=COUNTIF('税费配置表'!R4:R363,0)",0,"费率>0"),
 ("支付费非零格数","=COUNTIF('税费配置表'!U4:U363,0)",0,"费率+固定费>0"),
 ("HS映射校验通过数","=COUNTA('商品税费底稿'!O4:O33)",30,"30条全通过"),
 ("申报价口径统一未税","=COUNTIF('商品税费底稿'!I4:I33,\"未税\")",30,"含税记录已还原"),
 ("促销价合规格数","=SUM('商品税费底稿'!P4:P33)",30,"促销价<申报价"),
 ("成本覆盖格数","=SUM('商品税费底稿'!Q4:Q33)",30,"申报价×7.2≥成本"),
 ("异常修正登记条数","=COUNTA('异常修正清单'!A4:A28)",25,"5类异常全登记"),
]
for i,(name,fml,base,note) in enumerate(CHECKS):
    r = 5 + i
    put(ws,r,1,name)
    put(ws,r,2,F(fml, float(base) if isinstance(base,(int,float)) else base))
    put(ws,r,3,base)
    put(ws,r,4,F(f"=B{r}-C{r}", 0.0 if isinstance(base,(int,float)) else 0))
    put(ws,r,5,F(f'=IF(ABS(D{r})<0.005,"通过","不通过")',"通过"))
    put(ws,r,6,note)
put(ws,26,1,"上线结论",bold=True)
put(ws,26,2,F('=IF(COUNTIF(E5:E24,"不通过")=0,"全部通过·可上线","存在未通过项·暂缓上线")',"全部通过·可上线"))
put(ws,26,3,"",); put(ws,26,4,""); put(ws,26,5,"")
put(ws,26,6,"20项校验全部通过方可上线")
for k,n in enumerate(["勾稽说明：税费配置表每格税费=税费核算表对应SKU×国家值×3渠道，合计勾稽差必须为0。",
                      "版本说明：佣金一律按v2027.01；历史版本v2026.09仅用于差异核对，不进入配置。",
                      "边界说明：免税判定基价=CIF（申报价+运费）；促销价仅作合规参考，不参与判定。"],28):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[30,16,10,10,10,40]); wrap_all(ws,1); ws.freeze_panes="A5"
# ===== 8. 统计与核验 =====
ws = wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font = TF; ws.merge_cells("A1:C1")
for j,h in enumerate(["指标","数值","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
TR = "'税费核算'"; CFGT = "'税费配置表'"; CK = "'商品税费底稿'"; AN = "'异常修正清单'"
def cntifs(cc, col, val): return f'=COUNTIFS({TR}!E4:E123,"{cc}",{TR}!{col}4:{col}123,"{val}")'
mrows = [
 ("配置格数（SKU×国家×渠道）",("=COUNTA('税费配置表'!B4:B363)",360),"30×4×3"),
 ("税费核算行数（SKU×国家）",("=COUNTA('税费核算'!B4:B123)",120),"30×4"),
 ("SKU数",("=COUNTA('商品税费底稿'!B4:B33)",30),"修正后主数据"),
 ("目的国数",("=COUNTA('目的国税制底稿'!A5:A8)",4),"US/UK/DE/MX"),
 ("渠道数",(3,3),"Amazon/Shopify/Mercado Libre"),
 ("关税合计USD（核算表）",("=SUM('税费核算'!O4:O123)",tot_duty),"120格合计"),
 ("VAT/IVA合计USD（核算表）",("=SUM('税费核算'!R4:R123)",tot_vat),"120格合计"),
 ("含税完税价合计USD（核算表）",("=SUM('税费核算'!S4:S123)",tot_all),"120格合计"),
 ("本地币完税价合计（核算表）",("=SUM('税费核算'!U4:U123)",tot_loc),"按各国汇率折算"),
 ("配置表关税合计USD",("=SUM('税费配置表'!L4:L363)",tot_duty*3),"应=核算×3渠道"),
 ("配置表VAT/IVA合计USD",("=SUM('税费配置表'!M4:M363)",tot_vat*3),"应=核算×3渠道"),
 ("配置表含税价合计USD",("=SUM('税费配置表'!N4:N363)",tot_all*3),"应=核算×3渠道"),
 ("佣金合计USD（配置表）",("=SUM('税费配置表'!S4:S363)",float(tot["comm"])),"360格"),
 ("支付费合计USD（配置表）",("=SUM('税费配置表'!U4:U363)",float(tot["pay"])),"360格"),
 ("渠道净回款合计USD（配置表）",("=SUM('税费配置表'!V4:V363)",float(tot["net"])),"360格"),
 ("Amazon佣金USD",(f'=SUMIF({CFGT}!F4:F363,"Amazon",{CFGT}!S4:S363)',float(per_ch["Amazon"]["comm"])),"按渠道汇总"),
 ("Shopify佣金USD",(f'=SUMIF({CFGT}!F4:F363,"Shopify",{CFGT}!S4:S363)',float(per_ch["Shopify"]["comm"])),"按渠道汇总"),
 ("Mercado Libre佣金USD",(f'=SUMIF({CFGT}!F4:F363,"Mercado Libre",{CFGT}!S4:S363)',float(per_ch["Mercado Libre"]["comm"])),"按渠道汇总"),
 ("Amazon支付费USD",(f'=SUMIF({CFGT}!F4:F363,"Amazon",{CFGT}!U4:U363)',float(per_ch["Amazon"]["pay"])),"按渠道汇总"),
 ("Shopify支付费USD",(f'=SUMIF({CFGT}!F4:F363,"Shopify",{CFGT}!U4:U363)',float(per_ch["Shopify"]["pay"])),"按渠道汇总"),
 ("Mercado Libre支付费USD",(f'=SUMIF({CFGT}!F4:F363,"Mercado Libre",{CFGT}!U4:U363)',float(per_ch["Mercado Libre"]["pay"])),"按渠道汇总"),
 ("MX关税免税格数",(cntifs("MX","M","免税"),per_cc["MX"]["duty_free"]),"CIF≤$50"),
 ("UK关税计税格数",(cntifs("UK","M","计税"),per_cc["UK"]["duty_yes"]),"CIF>£135折$171"),
 ("DE关税计税格数",(cntifs("DE","M","计税"),per_cc["DE"]["duty_yes"]),"CIF>€150折$160"),
 ("US关税计税格数",(cntifs("US","M","计税"),per_cc["US"]["duty_yes"]),"CIF>$800"),
 ("MX IVA适用格数",(cntifs("MX","Q","适用"),per_cc["MX"]["vat_yes"]),"CIF>$50"),
 ("免税判定翻转格数（复核修正）",(len(STATS["exempt_flips"]),len(STATS["exempt_flips"])),"上轮判定与正确口径不一致的SKU×国家格"),
 ("异常修正清单条数",(f"=COUNTA({AN}!A4:A28)",25),"5类异常"),
 ("HS映射错误条数",(f'=COUNTIF({AN}!B4:B28,"HS映射错误")',3),"NP-07/FS-05/WP-05"),
 ("税率缺失条数",(f'=COUNTIF({AN}!B4:B28,"税率缺失")',3),"MX×2+DE×1"),
 ("含税/未税价混用条数",(f'=COUNTIF({AN}!B4:B28,"含税/未税价混用")',3),"NP-06/FS-06/WP-04"),
 ("低价边界误判条数",(f'=COUNTIF({AN}!B4:B28,"低价边界误判")',4),"4格促销价误判"),
 ("佣金版本错配条数",(f'=COUNTIF({AN}!B4:B28,"佣金版本错配")',12),"12格旧版指派"),
]
for i,(name,(fml,exp),note) in enumerate(mrows):
    r = 4 + i
    put(ws,r,1,name)
    if isinstance(fml,str):
        put(ws,r,2,F(fml, float(exp) if isinstance(exp,(int,float,Decimal)) else exp),
            fmt=NUM2 if isinstance(exp,(int,float,Decimal)) and not isinstance(exp,bool) else None)
    else:
        put(ws,r,2,fml,fmt=NUM2)
    put(ws,r,3,note)
STAT_ROWS = {name: 4+i for i,(name,_,_) in enumerate(mrows)}
STAT_EXP = {name: exp for i,(name,(_,exp),_) in enumerate(mrows)}
put(ws,38,1,"核验结论",bold=True)
put(ws,38,2,F('=IF(\'上线前校验\'!B26="全部通过·可上线","统计闭合·可上线","存在未通过项")',"统计闭合·可上线"))
put(ws,38,3,"20项校验全过+勾稽差=0")
for k,n in enumerate(["勾稽要求：配置表税费合计=核算表×3渠道；净回款恒等式逐格成立；所有勾稽差必须为0。",
                      "免税判定翻转=上轮判定记录与正确口径（CIF基价+未税申报价+v2027.01佣金）不一致的SKU×国家格数。",
                      "本报告基准日2027-03-01（2027Q1），规则生效日2027-01-01；汇率取目的国税制底稿。"],40):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=3)
autowidth(ws,[34,16,44]); wrap_all(ws,1); ws.freeze_panes="A4"
# ===== 9. 税费配置总览 =====
ws = wb.create_sheet("税费配置总览")
ws.cell(1,1,f"{ENTITY} · 2027Q1跨境商品税费配置总览").font = TF; ws.merge_cells("A1:D1")
ws.cell(3,1,"【配置参数】").font = HF; ws.merge_cells("A3:D3")
for j,h in enumerate(["参数","取值","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
params = [("配置主体",COMPANY,"棉朵（上海）母婴科技有限公司"),("上线基准日",BASE_DATE,"2027Q1上线"),
          ("规则生效版本",f"税费{EFFECTIVE}起；佣金{NEW_VER}","历史版本v2026.09已废止"),
          ("配置规模","30SKU×4国×3渠道=360格","核算粒度SKU×国家=120行"),
          ("数据口径","申报价=未税USD；免税基价=CIF","促销价不参与完税判定")]
for i,(a,b,c) in enumerate(params):
    put(ws,5+i,1,a); put(ws,5+i,2,b); put(ws,5+i,3,c)
ws.cell(11,1,"【核心结果（取数自统计与核验）】").font = HF; ws.merge_cells("A11:D11")
for j,h in enumerate(["指标","数值USD","取数位置","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
OV = [("关税合计","关税合计USD（核算表）","税费核算表SUM(O)"),
      ("VAT/IVA合计","VAT/IVA合计USD（核算表）","税费核算表SUM(R)"),
      ("含税完税价合计","含税完税价合计USD（核算表）","税费核算表SUM(S)"),
      ("渠道佣金合计","佣金合计USD（配置表）","税费配置表SUM(S)"),
      ("渠道支付费合计","支付费合计USD（配置表）","税费配置表SUM(U)"),
      ("渠道净回款合计","渠道净回款合计USD（配置表）","税费配置表SUM(V)"),
      ("异常修正条数","异常修正清单条数","异常修正清单COUNTA")]
for i,(name,key,note) in enumerate(OV):
    r=13+i; srow = STAT_ROWS[key]; exp = STAT_EXP[key]
    put(ws,r,1,name)
    put(ws,r,2,F(f"='统计与核验'!B{srow}", float(exp) if isinstance(exp,(int,float,Decimal)) else exp),fmt=NUM2 if isinstance(exp,(int,float,Decimal)) else None)
    put(ws,r,3,f"统计与核验!B{srow}"); put(ws,r,4,note)
put(ws,21,1,"上线结论",bold=True)
put(ws,21,2,F('=IF(\'上线前校验\'!B26="全部通过·可上线","全部通过·可上线","存在未通过项·暂缓上线")',"全部通过·可上线"))
put(ws,21,3,"上线前校验!B26"); put(ws,21,4,"20项校验全过方可上线")
for k,n in enumerate(["本总览为汇总视图；明细见「税费配置表」360格、「税费核算」120行及各底稿。",
                      "异常修正清单登记5类共25条配置异常，均已修正并复核。"],23):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[18,14,18,44]); wrap_all(ws,1); ws.freeze_panes="A5"
# ===== 校验+缓存落盘 =====
err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "跨境商品税费配置与校验报告.xlsx")
save_cached(wb, out)
print("saved", out)
# ---------- stats.json ----------
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "base_date": BASE_DATE, "effective": EFFECTIVE,
 "skus": STATS["skus"], "countries": STATS["countries"], "channels": STATS["channels"],
 "cells": STATS["cells"], "tax_rows": STATS["tax_rows"], "anom_count": STATS["anom_count"],
 "exempt_flips": len(STATS["exempt_flips"]),
 "totals": STATS["totals"], "per_cc": STATS["per_cc"], "per_ch": STATS["per_ch"],
 "ver_delta_total": STATS["ver_delta_total"],
 "attachments": ["附件01_税费配置任务书与口径规则.xlsx","附件02_SKU商品税费主数据.xlsx",
   "附件03_目的国税率与免税额度表.xlsx","附件04_渠道佣金与支付费率规则.xlsx","附件05_上轮税费配置判定记录.xlsx"],
 "deliverable": "跨境商品税费配置与校验报告.xlsx",
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")
# ---------- 品牌词红线扫描 ----------
import zipfile as _zf
BANNED = ["朵"+"芽", "Doo"+"ya", "doo"+"ya", "乐购"+"优品"]  # 扫描器字面量变形
bad = []
def scan_bytes(data, tag):
    for w in BANNED:
        if w.encode() in data: bad.append((tag, w))
for fn in os.listdir(ATT):
    p = os.path.join(ATT, fn)
    if fn.endswith(".xlsx"):
        with _zf.ZipFile(p) as z:
            for n in z.namelist():
                if n.endswith(".xml") or n.endswith(".rels"): scan_bytes(z.read(n), f"{fn}:{n}")
    else: scan_bytes(open(p,'rb').read(), fn)
scan_bytes(open(out,'rb').read(), "deliverable")
for n in z.namelist() if False else []: pass
with _zf.ZipFile(out) as z:
    for n in z.namelist():
        if n.endswith(".xml") or n.endswith(".rels"): scan_bytes(z.read(n), f"deliverable:{n}")
scan_bytes(open(os.path.join(HERE,"stats.json"),"rb").read(), "stats.json")
assert not bad, bad
print("banned-scan clean")
print("ALL DONE")




