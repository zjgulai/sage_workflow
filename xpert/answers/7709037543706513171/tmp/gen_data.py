#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037543706513171 抖音母婴焕新季新品拉新专项评估（棉朵BloomBaby 12个新品SKU×直播/短视频/商城3阵地）。"""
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

TID = "7709037543706513171"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ACT_START, ACT_END = date(2026, 10, 1), date(2026, 10, 20)   # 拉新活动期20天
ACT_DAYS = 20
BASE_END = date(2026, 9, 30)                                # 基线止日（上市日~09-30）
CHANNELS = ["直播", "短视频", "商城"]
SOURCES = ["千川投放", "达人带货", "自然流量"]
# 经营门槛（与附件01/05一致）
ROI_BAR, ROI_OK = 1.20, 1.00          # SKU/阵地 ROI 达标线/观察线
REFUND_CAP = 0.08                     # 专项综合退款率上限
SKU_NEW_MIN = 0.20                    # 专项新客净GMV占比下限
CHAN_NEW_MIN = 0.15                   # 阵地新客净GMV占比下限
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xround2(x): return float(D(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# SKU 主数据：
# (sku_id, 品名, 类目, 活动售价, 货品成本率, 上市日,
#  直播/短视频/商城 订单GMV权重, 退款率, 活动期净GMV目标, 活动期新客净GMV目标,
#  基线订单GMV, 基线退款GMV, 基线新客GMV, 基线新客退款GMV,
#  直播佣金率, 短视频佣金率, 千川广告预算, 直播样品成本, 短视频样品成本, 平台补贴(品牌承担),
#  千川流量占比, 达人流量占比, 客单件数系数, 支付买家/订单笔数比)
SKU_PARAMS = [
 ("F-01","BloomBaby 有机藜麦米粉 225g","辅食",89.00,0.46,"2026-09-05",
  0.52,0.23,0.25,0.05,320000,150000, 150000,8000,95000,5000,
  0.22,0.15,70000,12000,5000,26000, 0.38,0.30,1.15,0.85),
 ("F-02","BloomBaby 蓝莓果泥吸吸袋 120g×6袋","辅食",59.00,0.44,"2026-09-08",
  0.48,0.25,0.27,0.06,265000,120000, 110000,6000,70000,3500,
  0.20,0.13,68000,9000,4000,20000, 0.36,0.28,1.12,0.84),
 ("F-03","BloomBaby 婴幼儿益生菌滴剂 5ml×20支","辅食",129.00,0.50,"2026-09-12",
  0.58,0.20,0.22,0.07,150000,70000, 70000,4000,45000,2500,
  0.25,0.16,58000,8000,3000,14000, 0.42,0.30,1.18,0.82),
 ("F-04","BloomBaby 深海鱼油DHA藻油 30粒","辅食",99.00,0.48,"2026-09-15",
  0.45,0.28,0.27,0.06,215000,98000, 95000,5000,60000,3000,
  0.18,0.12,42000,10000,4500,17000, 0.34,0.26,1.14,0.86),
 ("W-01","BloomBaby 婴儿润肤乳 300ml","洗护",69.00,0.40,"2026-09-06",
  0.42,0.26,0.32,0.045,250000,135000, 130000,7000,80000,4000,
  0.20,0.13,56000,8000,3500,17000, 0.35,0.27,1.13,0.85),
 ("W-02","BloomBaby 婴儿洗发沐浴二合一 400ml","洗护",79.00,0.42,"2026-09-10",
  0.40,0.30,0.30,0.06,210000,82000, 100000,5000,95000,4800,
  0.22,0.15,56000,7000,3000,14000, 0.38,0.30,1.16,0.83),
 ("W-03","BloomBaby 免洗洗手液 50ml×3支","洗护",45.00,0.38,"2026-09-16",
  0.38,0.32,0.30,0.05,180000,80000, 230000,15000,140000,9000,
  0.12,0.08,50000,5000,2000,11000, 0.30,0.15,1.10,0.80),
 ("W-04","BloomBaby 婴儿物理防晒霜 SPF30 50ml","洗护",89.00,0.44,"2026-09-18",
  0.44,0.28,0.28,0.065,160000,70000, 90000,5000,60000,3500,
  0.20,0.13,40000,7000,3000,12000, 0.33,0.25,1.15,0.84),
 ("B-01","BloomBaby 宽口径防胀气玻璃奶瓶 240ml","喂养器具",109.00,0.52,"2026-09-07",
  0.55,0.22,0.23,0.05,290000,135000, 120000,6000,75000,4000,
  0.24,0.16,44000,11000,5000,21000, 0.40,0.32,1.17,0.85),
 ("B-02","BloomBaby 母婴级硅胶奶嘴 3档流速×6","喂养器具",39.00,0.46,"2026-09-11",
  0.50,0.28,0.22,0.075,95000,40000, 45000,3500,30000,2200,
  0.26,0.17,30000,5000,2500,8000, 0.34,0.33,1.08,0.82),
 ("B-03","BloomBaby 防漏吸管学饮杯 300ml","喂养器具",79.00,0.50,"2026-09-14",
  0.48,0.26,0.26,0.055,210000,90000, 80000,4500,50000,2800,
  0.22,0.14,52000,8000,3500,16000, 0.36,0.28,1.14,0.84),
 ("B-04","BloomBaby 硅胶辅食碗×3+婴儿围兜","喂养器具",69.00,0.48,"2026-09-20",
  0.42,0.30,0.28,0.05,150000,65000, 55000,3000,35000,1800,
  0.20,0.13,34000,6000,2500,11000, 0.32,0.26,1.12,0.83),
]
CVR_BASE = {"直播": 0.034, "短视频": 0.021, "商城": 0.046}   # 支付转化率基准（按阵地）
CVR_BAR = 0.02                            # 阵地支付转化率门槛
NEW_BOOST = [1.5, 1.3, 0.5]               # 新客向直播/短视频倾斜的阵地权重系数

# ---------- SKU×阵地订单/成本/基线计算 ----------
SKUS = []
ORDER_ROWS = []   # (sku,ch) -> dict：附件03/底稿订单汇总
COST_ROWS = []    # (sku,ch) -> dict：附件04成本明细
SRC_ROWS = []     # (sku,src) -> dict：附件04流量来源
for i, p in enumerate(SKU_PARAMS):
    (sid, name, cat, price, crate, launch, wl, ws, wm, rr, N, NN,
     bo, br, bng, bnrg, clr, csr, ads, spl, sps, sub, qz, dr, basket, buyer) = p
    weights = [wl, ws, wm]
    assert abs(sum(weights) - 1.0) < 1e-9 and abs(qz + dr) < 1.0
    ldate = dt(launch)
    b_days = (BASE_END - ldate).days + 1
    assert 5 <= b_days <= 30
    # 活动期订单/退款/新客总量（净GMV口径闭合：订单GMV-退款GMV=净GMV目标）
    G = money(D(N) / (D(1) - D(rr)))
    refund_total = G - money(N)
    new_gmv = money(D(NN) / (D(1) - D(rr)))
    new_refund = new_gmv - money(NN)
    assert new_gmv <= G and new_refund <= refund_total
    orders_total = int(round(float(G) / (price * basket)))
    new_orders_total = int(round(float(new_gmv) / (price * basket * 1.18)))
    assert 0 < new_orders_total < orders_total
    # 基线净额
    b_net = money(bo) - money(br)
    b_new_net = money(bng) - money(bnrg)
    assert b_net > 0 and 0 <= b_new_net <= b_net
    combos = {}
    gmv_rest = [money(G * D(w)) for w in weights[:2]]
    gmv_rest.append(G - gmv_rest[0] - gmv_rest[1])
    ref_rest = [money(refund_total * D(w)) for w in weights[:2]]
    ref_rest.append(refund_total - ref_rest[0] - ref_rest[1])
    # 新客按差异化阵地权重分配（拉新向直播/短视频倾斜，商城以承接为主）
    nw = [weights[k] * NEW_BOOST[k] for k in range(3)]
    nw_sum = sum(nw)
    nw = [x / nw_sum for x in nw]
    ng_rest = [money(new_gmv * D(nw[k])) for k in range(2)]
    ng_rest.append(new_gmv - ng_rest[0] - ng_rest[1])
    nr_rest = [money(new_refund * D(nw[k])) for k in range(2)]
    nr_rest.append(new_refund - nr_rest[0] - nr_rest[1])
    ord_rest = [int(round(orders_total * weights[0])), int(round(orders_total * weights[1]))]
    ord_rest.append(orders_total - ord_rest[0] - ord_rest[1])
    nord_rest = [int(round(new_orders_total * nw[0])), int(round(new_orders_total * nw[1]))]
    nord_rest.append(new_orders_total - nord_rest[0] - nord_rest[1])
    for k, ch in enumerate(CHANNELS):
        gmv_c, ref_c = gmv_rest[k], ref_rest[k]
        ng_c, nr_c = ng_rest[k], nr_rest[k]
        net_c = gmv_c - ref_c
        new_net_c = ng_c - nr_c
        assert net_c > 0 and new_net_c >= 0 and new_net_c <= net_c
        oc, noc = ord_rest[k], nord_rest[k]
        assert oc > 0 and 0 <= noc <= oc
        # 访客/买家/退款笔数（确定性抖动，口径见附件03）
        jit = 0.90 + 0.20 * (((i * 7 + k * 5) % 10) / 10.0)
        cvr = CVR_BASE[ch] * jit
        visitors = int(round(oc / cvr))
        buyers = int(round(oc * buyer))
        ref_orders = max(1, int(round(oc * min(0.90, rr * 1.6))))
        assert visitors > oc and buyers <= oc and ref_orders <= oc
        combos[ch] = dict(gmv=gmv_c, refund=ref_c, net=net_c, new_gmv=ng_c,
                          new_refund=nr_c, new_net=new_net_c, orders=oc,
                          new_orders=noc, visitors=visitors, buyers=buyers,
                          ref_orders=ref_orders)
        ORDER_ROWS.append(dict(sku=sid, ch=ch, **combos[ch]))
    # 拉新成本（SKU×阵地）：佣金按渠道GMV费率、广告/补贴按GMV占比拆分、样品按阵地归集
    cost_rows = {}
    comm = [money(gmv_rest[0] * D(clr)), money(gmv_rest[1] * D(csr)), money(0)]
    ads_parts = [money(ads * gmv_rest[0] / G), money(ads * gmv_rest[1] / G)]
    ads_parts.append(ads - ads_parts[0] - ads_parts[1])
    sub_parts = [money(sub * gmv_rest[0] / G), money(sub * gmv_rest[1] / G)]
    sub_parts.append(sub - sub_parts[0] - sub_parts[1])
    samples = [money(spl), money(sps), money(0)]
    for k, ch in enumerate(CHANNELS):
        cost_rows[ch] = dict(comm=comm[k], ads=ads_parts[k], sample=samples[k], sub=sub_parts[k])
        COST_ROWS.append(dict(sku=sid, ch=ch, **cost_rows[ch]))
    # 流量来源（SKU级）：千川/达人/自然流量
    nat_share = D(1) - D(qz) - D(dr)
    src_defs = [("千川投放", D(qz)), ("达人带货", D(dr)), ("自然流量", nat_share)]
    sg = [money(G * s) for _, s in src_defs[:2]]
    sg.append(G - sg[0] - sg[1])
    so = [int(round(orders_total * float(src_defs[0][1]))), int(round(orders_total * float(src_defs[1][1])))]
    so.append(orders_total - so[0] - so[1])
    sn = [int(round(new_orders_total * float(src_defs[0][1]))), int(round(new_orders_total * float(src_defs[1][1])))]
    sn.append(new_orders_total - sn[0] - sn[1])
    for k, (src, _) in enumerate(src_defs):
        assert sg[k] > 0 and so[k] >= 0 and sn[k] <= so[k]
        SRC_ROWS.append(dict(sku=sid, src=src, gmv=sg[k], orders=so[k], new_orders=sn[k]))
    # SKU级实算指标（与交付物公式逐位同口径：float路径+ROUND_HALF_UP）
    invest_d = sum((cost_rows[ch]["comm"] + cost_rows[ch]["ads"] + cost_rows[ch]["sample"]
                    + cost_rows[ch]["sub"] for ch in CHANNELS), D("0.00"))
    invest = 0.0
    goods = 0.0
    contrib = 0.0
    net_sum = 0.0
    for ch in CHANNELS:
        cr = cost_rows[ch]
        inv_c = float(cr["comm"]) + float(cr["ads"]) + float(cr["sample"]) + float(cr["sub"])
        net_f = float(combos[ch]["gmv"]) - float(combos[ch]["refund"])
        goods_c = xround2(net_f * crate)
        invest += inv_c
        goods += goods_c
        contrib += (net_f - goods_c) - inv_c
        net_sum += net_f
    assert abs(invest - float(invest_d)) < 0.02
    roi = net_sum / invest if invest > 0 else 0.0
    net_f, nn_f = net_sum, 0.0
    for ch in CHANNELS:
        nn_f += float(combos[ch]["new_gmv"]) - float(combos[ch]["new_refund"])
    b_net_f = float(b_net); b_new_f = float(b_new_net)
    inc = net_f - (b_net_f / b_days) * ACT_DAYS
    new_inc = nn_f - (b_new_f / b_days) * ACT_DAYS
    nat_gmv = sum((r["gmv"] for r in SRC_ROWS if r["sku"] == sid and r["src"] == "自然流量"), D("0.00"))
    nat_base = float(bo) / b_days * ACT_DAYS
    nat_chg = float(nat_gmv) / nat_base - 1.0 if nat_base > 0 else 0.0
    refund_rate = float(refund_total) / float(G)
    new_share = nn_f / net_f if net_f > 0 else 0.0
    # 判定（与附件05规则一致；contrib/net_sum/invest 均为float）
    if contrib < 0 or roi < ROI_OK:
        verdict = "拉新未达标"
    elif contrib >= 0 and roi >= ROI_BAR and inc > 0 and new_inc > 0:
        verdict = "拉新达标"
    else:
        verdict = "拉新待优化"
    SKUS.append(dict(id=sid, name=name, cat=cat, price=price, crate=crate, launch=ldate,
                     b_days=b_days, weights=weights, refund_rate_param=rr,
                     net=money(N), net_sum=net_sum, new_net=money(NN), order_gmv=G, refund_gmv=refund_total,
                     new_gmv=new_gmv, new_refund=new_refund,
                     orders_total=orders_total, new_orders_total=new_orders_total,
                     combos=combos, invest=invest, goods=goods, contrib=contrib,
                     roi=roi, inc=inc, new_inc=new_inc, nat_gmv=nat_gmv,
                     nat_base=nat_base, nat_chg=nat_chg, refund_rate=refund_rate,
                     new_share=new_share, verdict=verdict,
                     b_order=money(bo), b_refund=money(br), b_net=b_net,
                     b_new_gmv=money(bng), b_new_refund=money(bnrg), b_new_net=b_new_net,
                     idx=i))

# ---------- 汇总与断言 ----------
CNT_VERDICT = Counter(s["verdict"] for s in SKUS)
# 边界安全断言：判定量距阈值足够远
for s in SKUS:
    assert abs(float(s["contrib"])) > 500, (s["id"], s["contrib"])
    assert abs(s["roi"] - ROI_BAR) > 0.02 and abs(s["roi"] - ROI_OK) > 0.02, (s["id"], s["roi"])
    assert abs(s["inc"]) > 2000 and abs(s["new_inc"]) > 2000, (s["id"], s["inc"], s["new_inc"])
    assert abs(s["refund_rate"] - REFUND_CAP) > 0.003, (s["id"], s["refund_rate"])
# 计数闭合
assert len(SKUS) == 12 and len(ORDER_ROWS) == 36 and len(COST_ROWS) == 36 and len(SRC_ROWS) == 36
for s in SKUS:
    assert sum((r["gmv"] for r in ORDER_ROWS if r["sku"] == s["id"]), D(0)) == s["order_gmv"]
    assert sum((r["refund"] for r in ORDER_ROWS if r["sku"] == s["id"]), D(0)) == s["refund_gmv"]
    assert sum((r["new_gmv"] for r in ORDER_ROWS if r["sku"] == s["id"]), D(0)) == s["new_gmv"]
    assert sum((r["new_refund"] for r in ORDER_ROWS if r["sku"] == s["id"]), D(0)) == s["new_refund"]
    assert sum((r["orders"] for r in ORDER_ROWS if r["sku"] == s["id"])) == s["orders_total"]
    assert sum((r["new_orders"] for r in ORDER_ROWS if r["sku"] == s["id"])) == s["new_orders_total"]
    assert sum((r["gmv"] for r in SRC_ROWS if r["sku"] == s["id"]), D(0)) == s["order_gmv"]
    assert sum((r["orders"] for r in SRC_ROWS if r["sku"] == s["id"])) == s["orders_total"]
    assert sum((r["new_orders"] for r in SRC_ROWS if r["sku"] == s["id"])) == s["new_orders_total"]
    assert abs(float(sum((r["comm"] + r["ads"] + r["sample"] + r["sub"] for r in COST_ROWS if r["sku"] == s["id"]), D(0))) - s["invest"]) < 0.005
print("skus=12 combos=36 srcs=36 verdicts:", dict(CNT_VERDICT))
for s in SKUS:
    print(s["id"], s["cat"], "net=", s["net"], "new_net=", s["new_net"], "invest=", s["invest"],
          "contrib=", s["contrib"], "roi=%.4f" % s["roi"], "inc=%.0f" % s["inc"],
          "new_inc=%.0f" % s["new_inc"], s["verdict"])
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
# 附件01：拉新评估任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"拉新评估任务书",f"{ENTITY} · 抖音母婴焕新季新品拉新专项评估任务书",["项目","内容"],[
 ["评估主体",f"{COMPANY}（品牌：{ENTITY}）抖音店铺"],["评估对象","12个焕新季新品SKU（辅食4个、洗护4个、喂养器具4个）"],
 ["评估阵地","抖音平台直播、短视频、商城3个经营阵地"],["活动期","2026-10-01至2026-10-20，共20天"],
 ["基线期","各SKU上市日（2026-09-05至2026-09-20）至2026-09-30，自然流量期"],
 ["输入数据","新品订单、退款、新客标识、样品成本、达人分佣、千川广告、平台补贴、活动前新品基线、自然流量对照"],
 ["输出","抖音焕新季新品拉新经营结果评估报告.xlsx：净GMV/贡献利润/ROI/新客增量GMV/分阵地转化/SKU成本结构与经营门槛判定"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"经营口径与计算规则",f"{ENTITY} · 经营口径与计算规则",["口径项","规则","说明"],[
 ["订单GMV","活动期该SKU该阵地全部支付订单金额合计（含新客与老客）","单位元，未扣退款"],
 ["退款GMV","活动期该SKU该阵地退款金额合计（含部分退款按退款金额口径）","单位元"],
 ["净GMV","订单GMV−退款GMV","贡献利润与增量GMV的分子口径"],
 ["新客标识","买家在抖音店铺首单判定为新客；非首单为老客","新客订单/新客GMV按此口径归集"],
 ["新客净GMV","新客订单GMV−新客退款GMV","拉新核心产出指标"],
 ["增量GMV","活动期净GMV−基线日均净GMV×活动天数","剔除新品自然延续基线后的拉动增量"],
 ["新客增量GMV","活动期新客净GMV−基线日均新客净GMV×活动天数","衡量拉新带来的新增买家贡献"],
 ["自然流量对照","流量来源=自然流量的订单GMV，与基线日均订单GMV×活动天数对比得自然流量对照增幅","用于区分活动拉动与自然增长"],
 ["货品成本","SKU×阵地净GMV×该SKU货品成本率，逐格ROUND_HALF_UP保留2位","成本率见附件02 SKU档案"],
 ["拉新投入","达人分佣+千川广告消耗+样品成本+平台补贴（品牌承担部分）","样品成本按寄样阵地归集，商城阵地为0"],
 ["贡献利润","净GMV−货品成本−拉新投入","SKU/阵地/专项三级均适用"],
 ["费用ROI","净GMV÷拉新投入","投入产出比，分母为0时按0处理"],
 ["支付转化率","支付买家数÷访客数UV","阵地转化核心指标"],
 ["退款率","退款GMV÷订单GMV","专项门槛≤8.00%"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比/比率保留6位小数"],
 ["勾稽要求","分项合计=合计；订单汇总=流量来源合计；阵地合计=SKU合计","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"经营门槛与分档标准",f"{ENTITY} · 经营门槛与分档标准",["项目","阈值/界值","判定规则"],[
 ["专项门槛-贡献利润","贡献利润合计≥0","达成经营门槛的必要条件之一"],
 ["专项门槛-综合ROI","净GMV合计÷拉新投入合计≥1.20","投入产出门槛"],
 ["专项门槛-增量GMV","增量GMV合计>0","活动须跑赢新品自然基线"],
 ["专项门槛-新客增量GMV","新客增量GMV合计>0","拉新须带来新增买家净贡献"],
 ["专项门槛-退款率","退款GMV合计÷订单GMV合计≤8.00%","退款风险上限"],
 ["专项门槛-新客占比","新客净GMV合计÷净GMV合计≥20%","拉新结构门槛"],
 ["SKU档位-拉新达标","贡献利润≥0 且 ROI≥1.20 且 增量GMV>0 且 新客增量GMV>0","四条件同时满足"],
 ["SKU档位-拉新未达标","贡献利润<0 或 ROI<1.00","任一不满足即未达标"],
 ["SKU档位-拉新待优化","贡献利润≥0 且 ROI≥1.00，但不满足达标条件","盈利但拉新质量不足"],
 ["阵地档位-阵地达标","贡献利润≥0 且 ROI≥1.20 且 新客净GMV占比≥15% 且 支付转化率≥2.00%","阵地级不考核增量GMV（基线未按阵地拆分）"],
 ["阵地档位-阵地未达标","贡献利润<0 或 ROI<1.00","任一不满足即未达标"],
 ["阵地档位-阵地待优化","贡献利润≥0 且 ROI≥1.00，但不满足达标条件","盈利但结构/转化不足"],
 ["判定优先级","未达标→达标→待优化，互斥分类","先命中先判定"]],
 [20,52,72])
wb.save(os.path.join(ATT,"附件01_拉新评估任务书与口径规则.xlsx"))

# 附件02：SKU档案与新品基线台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU档案",f"{ENTITY} · 12个新品SKU档案",
 ["SKU_ID","品名","类目","活动售价(元)","货品成本率","上市日期","基线天数"],
 [[s["id"],s["name"],s["cat"],f2(s["price"]),s["crate"],s["launch"],s["b_days"]] for s in SKUS],
 [10,44,10,14,12,14,10],{4:NUM2,5:'0.00',6:"yyyy-mm-dd",7:INT},
 ["活动售价为拉新活动期统一售价；货品成本率=货品成本÷净GMV，逐格核算；上市日至2026-09-30为基线期。"])
sheet_table(wb,"新品基线台账",f"{ENTITY} · 新品上市至2026-09-30基线台账",
 ["SKU_ID","基线起","基线止","基线天数","基线订单GMV","基线退款GMV","基线新客GMV","基线新客退款GMV"],
 [[s["id"],s["launch"],BASE_END.isoformat(),s["b_days"],f2(s["b_order"]),f2(s["b_refund"]),f2(s["b_new_gmv"]),f2(s["b_new_refund"])] for s in SKUS],
 [10,14,14,10,16,16,16,18],{2:"yyyy-mm-dd",3:"yyyy-mm-dd",5:NUM2,6:NUM2,7:NUM2,8:NUM2},
 ["基线期为新品上市后纯自然流量期（未投千川、未做达人合作）；基线净GMV=基线订单GMV−基线退款GMV，基线新客净GMV=基线新客GMV−基线新客退款GMV，由交付物复算。"])
sheet_table(wb,"口径说明",f"{ENTITY} · SKU档案与基线口径",["字段","说明"],[
 ["SKU_ID","F-01~F-04辅食、W-01~W-04洗护、B-01~B-04喂养器具，共12个"],
 ["上市日期","新品在抖音店铺正式开售日；基线期自该日起算"],
 ["基线天数","上市日至2026-09-30的自然流量天数，首尾日计入"],
 ["基线订单GMV/退款GMV","基线期全部支付订单金额与退款金额（未扣券后口径）"],
 ["基线新客GMV/新客退款GMV","基线期新客买家订单金额与对应退款金额"],
 ["基线日均口径","基线净GMV÷基线天数、基线新客净GMV÷基线天数、基线订单GMV÷基线天数，均由交付物复算"],
 ["自然流量对照基准","基线日均订单GMV×20天，与活动期自然流量订单GMV对比"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_SKU档案与新品基线台账.xlsx"))

# 附件03：订单经营汇总台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"订单经营汇总",f"{ENTITY} · 活动期订单经营汇总（12SKU×3阵地=36行）",
 ["SKU_ID","阵地","访客数UV","支付买家数","订单笔数","新客订单笔数","订单GMV","新客GMV","退款笔数","退款GMV","新客退款GMV"],
 [[r["sku"],r["ch"],r["visitors"],r["buyers"],r["orders"],r["new_orders"],
   f2(r["gmv"]),f2(r["new_gmv"]),r["ref_orders"],f2(r["refund"]),f2(r["new_refund"])] for r in ORDER_ROWS],
 [10,10,12,12,10,12,14,14,10,14,14],{3:INT,4:INT,5:INT,6:INT,7:NUM2,8:NUM2,9:INT,10:NUM2,11:NUM2},
 ["访客数UV为抖音后台口径；支付买家数为去重支付买家；新客=抖音店铺首单买家；金额单位元；净GMV=订单GMV−退款GMV由交付物复算。"])
sheet_table(wb,"汇总口径",f"{ENTITY} · 订单汇总口径",["字段","口径","说明"],[
 ["阵地","直播/短视频/商城","按成交阵地归集，商城含商品卡与搜索承接"],
 ["访客数UV","阵地页面/直播间去重访客","转化率分母"],
 ["支付买家数","支付成功的去重买家","转化率分子"],
 ["订单笔数","支付成功订单数（含同买家多笔）","客单结构分析用"],
 ["新客订单笔数","其中新客买家支付订单数","新客结构分析用"],
 ["订单GMV","支付订单金额合计","未扣退款"],
 ["新客GMV","新客买家支付订单金额合计","未扣退款"],
 ["退款笔数/退款GMV","退款订单数与退款金额合计","新客退款GMV=新客GMV×同SKU退款率归集"],
 ["闭合要求","同一SKU三阵地合计=SKU总量；12SKU合计=专项总量","勾稽差必须为0"]],
 [16,44,72])
wb.save(os.path.join(ATT,"附件03_订单经营汇总台账.xlsx"))

# 附件04：流量来源与拉新成本台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"流量来源GMV",f"{ENTITY} · 活动期流量来源订单GMV（12SKU×3来源=36行）",
 ["SKU_ID","流量来源","订单GMV","订单笔数","新客订单笔数"],
 [[r["sku"],r["src"],f2(r["gmv"]),r["orders"],r["new_orders"]] for r in SRC_ROWS],
 [10,12,14,12,14],{3:NUM2,4:INT,5:INT},
 ["千川投放=千川广告引流成交；达人带货=达人直播/短视频挂车成交；自然流量=搜索/推荐/店铺自然访问成交；商城阵地无达人带货。"])
sheet_table(wb,"拉新成本明细",f"{ENTITY} · 拉新成本明细（12SKU×3阵地=36行）",
 ["SKU_ID","阵地","达人分佣","千川广告消耗","样品成本","平台补贴(品牌承担)"],
 [[r["sku"],r["ch"],f2(r["comm"]),f2(r["ads"]),f2(r["sample"]),f2(r["sub"])] for r in COST_ROWS],
 [10,10,14,14,12,18],{3:NUM2,4:NUM2,5:NUM2,6:NUM2},
 ["达人分佣仅直播/短视频阵地发生，商城为0；样品成本为寄样给达人的实物与物流成本，按寄样阵地归集；千川广告与平台补贴按各阵地订单GMV占比拆分至SKU。"])
sheet_table(wb,"成本口径",f"{ENTITY} · 拉新成本口径",["成本项","口径","说明"],[
 ["达人分佣","直播/短视频带货成交的佣金与服务费","按渠道订单GMV×佣金率核算，商城阵地为0"],
 ["千川广告消耗","千川投放（直播投放/短视频投放/商品卡全站推）消耗","按SKU预算在各阵地订单GMV占比拆分"],
 ["样品成本","寄送达人/机构样品的采购与物流成本","直播样品与短视频样品分列，商城阵地为0"],
 ["平台补贴(品牌承担)","品牌方按协议承担的平台满减/红包补贴","按各阵地订单GMV占比拆分"],
 ["拉新投入合计","达人分佣+千川广告+样品成本+平台补贴","SKU/阵地/专项三级合计必须一致"],
 ["货品成本","净GMV×SKU货品成本率","成本率见附件02，不在本表重复列示"]],
 [20,44,72])
wb.save(os.path.join(ATT,"附件04_流量来源与拉新成本台账.xlsx"))

# 附件05：经营门槛与判定规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"专项经营门槛",f"{ENTITY} · 专项经营门槛（6项，全部满足=达成经营门槛）",
 ["门槛项","阈值","判定"],[
 ["贡献利润合计","≥0","净GMV覆盖货品成本与全部拉新投入"],
 ["综合费用ROI","≥1.20","净GMV合计÷拉新投入合计"],
 ["增量GMV合计",">0","活动净GMV跑赢新品自然基线"],
 ["新客增量GMV合计",">0","拉新带来新增买家净贡献"],
 ["综合退款率","≤8.00%","退款GMV合计÷订单GMV合计"],
 ["新客净GMV占比",">=20%","新客净GMV合计÷净GMV合计"]],
 [20,16,72])
sheet_table(wb,"SKU与阵地判定规则",f"{ENTITY} · SKU/阵地判定规则矩阵",["层级","档位","条件（互斥，按优先级）"],[
 ["SKU","拉新未达标","贡献利润<0 或 费用ROI<1.00"],
 ["SKU","拉新达标","贡献利润≥0 且 费用ROI≥1.20 且 增量GMV>0 且 新客增量GMV>0"],
 ["SKU","拉新待优化","贡献利润≥0 且 费用ROI≥1.00，但不满足拉新达标"],
 ["阵地","阵地未达标","贡献利润<0 或 费用ROI<1.00"],
 ["阵地","阵地达标","贡献利润≥0 且 费用ROI≥1.20 且 新客净GMV占比≥15% 且 支付转化率≥2.00%"],
 ["阵地","阵地待优化","贡献利润≥0 且 费用ROI≥1.00，但不满足阵地达标"],
 ["专项","达成经营门槛","6项专项门槛全部满足"],
 ["专项","未达成经营门槛","任一专项门槛不满足"]],
 [10,14,80])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["SKU×阵地覆盖","12SKU×3阵地=36行","逐项判定=36行"],
 ["订单汇总闭合","同一SKU三阵地订单GMV/订单笔数/新客订单笔数合计=SKU总量","12SKU合计=专项总量"],
 ["流量来源闭合","同一SKU千川+达人+自然流量订单GMV=SKU订单GMV","36行合计=专项订单GMV"],
 ["成本闭合","同一SKU×阵地四项成本合计=拉新投入","阵地合计=SKU合计=专项合计"],
 ["期间复算","12SKU×基线/活动两期","基线期=上市日至2026-09-30，活动期=2026-10-01至10-20"],
 ["判定分布","SKU三档合计=12；阵地三档合计=3；专项门槛6项","互斥分类，合计闭合"],
 ["金额勾稽","所有分项合计=合计，差异=0","订单GMV−退款GMV=净GMV逐行成立"]],
 [18,52,52])
wb.save(os.path.join(ATT,"附件05_经营门槛与判定规则矩阵.xlsx"))
print("attachments saved")
# ---------- deliverable ----------
ORD = {(r["sku"], r["ch"]): r for r in ORDER_ROWS}
CST = {(r["sku"], r["ch"]): r for r in COST_ROWS}
SRC = {(r["sku"], r["src"]): r for r in SRC_ROWS}
MXS = "'SKU阵地经营矩阵'"; SKUSUM = "'SKU经营汇总'"; CHAN = "'阵地经营拆解'"
NEWC = "'新客增量对照'"; SNAP = "'经营底稿'"; OV = "'评估结论总览'"
SKU_SNAP = f"{SNAP}!$A$6:$E$17"
ORD_SNAP = f"{SNAP}!$A$21:$L$56"
COST_SNAP = f"{SNAP}!$A$60:$G$95"
BASE_SNAP = f"{SNAP}!$A$99:$G$110"
SRC_SNAP = f"{SNAP}!$A$114:$E$149"
P_DAYS, P_ROIB, P_ROIO, P_REFC, P_SKUN, P_CHANN, P_CVRB = (f"{OV}!$B${n}" for n in (3,4,5,6,7,8,9))

# 每SKU汇总期望值（与公式逐位同口径）
AGG = {}
for s in SKUS:
    sid = s["id"]; a = dict(gmv=0.0, refund=0.0, net=0.0, newnet=0.0, orders=0, new_orders=0,
                           visitors=0, buyers=0, goods=0.0, comm=0.0, ads=0.0, sample=0.0,
                           sub=0.0, invest=0.0, contrib=0.0)
    for ch in CHANNELS:
        o = ORD[(sid, ch)]; c = CST[(sid, ch)]
        gmv_f = float(o["gmv"]); ref_f = float(o["refund"]); net_f = gmv_f - ref_f
        a["gmv"] += gmv_f; a["refund"] += ref_f; a["net"] += net_f
        a["newnet"] += float(o["new_gmv"]) - float(o["new_refund"])
        a["orders"] += o["orders"]; a["new_orders"] += o["new_orders"]
        a["visitors"] += o["visitors"]; a["buyers"] += o["buyers"]
        goods_f = xround2(net_f * s["crate"])
        inv_f = ((float(c["comm"]) + float(c["ads"])) + float(c["sample"])) + float(c["sub"])
        a["goods"] += goods_f; a["comm"] += float(c["comm"]); a["ads"] += float(c["ads"])
        a["sample"] += float(c["sample"]); a["sub"] += float(c["sub"]); a["invest"] += inv_f
        a["contrib"] += (net_f - goods_f) - inv_f
    bo_f = float(s["b_order"]); br_f = float(s["b_refund"])
    bng_f = float(s["b_new_gmv"]); bnrg_f = float(s["b_new_refund"])
    z_f = bo_f - br_f; ae_f = bng_f - bnrg_f
    a.update(roi=a["net"] / a["invest"] if a["invest"] > 0 else 0.0,
             refund_rate=a["refund"] / a["gmv"] if a["gmv"] > 0 else 0.0,
             new_share=a["newnet"] / a["net"] if a["net"] > 0 else 0.0,
             cvr=a["buyers"] / a["visitors"] if a["visitors"] > 0 else 0.0,
             cost_rate=a["invest"] / a["net"] if a["net"] > 0 else 0.0,
             z=z_f, aa=z_f / s["b_days"], ae=ae_f, af=ae_f / s["b_days"],
             ai=float(SRC[(sid, "自然流量")]["gmv"]))
    a["ab"] = a["aa"] * ACT_DAYS; a["ac"] = a["net"] - a["ab"]; a["ad"] = a["ac"] / a["ab"] if a["ab"] else 0.0
    a["ag"] = a["af"] * ACT_DAYS; a["ah"] = a["newnet"] - a["ag"]
    a["aj"] = a["ai"] / max((bo_f / s["b_days"]) * ACT_DAYS, 1.0) - 1.0
    AGG[sid] = a
# 阵地汇总期望值
CH_AGG = {}
for ch in CHANNELS:
    a = dict(gmv=0.0, refund=0.0, net=0.0, newnet=0.0, orders=0, new_orders=0,
             visitors=0, buyers=0, goods=0.0, invest=0.0, contrib=0.0)
    for s in SKUS:
        sid = s["id"]; o = ORD[(sid, ch)]; c = CST[(sid, ch)]
        gmv_f = float(o["gmv"]); ref_f = float(o["refund"]); net_f = gmv_f - ref_f
        a["gmv"] += gmv_f; a["refund"] += ref_f; a["net"] += net_f
        a["newnet"] += float(o["new_gmv"]) - float(o["new_refund"])
        a["orders"] += o["orders"]; a["new_orders"] += o["new_orders"]
        a["visitors"] += o["visitors"]; a["buyers"] += o["buyers"]
        goods_f = xround2(net_f * s["crate"])
        inv_f = ((float(c["comm"]) + float(c["ads"])) + float(c["sample"])) + float(c["sub"])
        a["goods"] += goods_f; a["invest"] += inv_f; a["contrib"] += (net_f - goods_f) - inv_f
    a["roi"] = a["net"] / a["invest"] if a["invest"] > 0 else 0.0
    a["new_share"] = a["newnet"] / a["net"] if a["net"] > 0 else 0.0
    a["cvr"] = a["buyers"] / a["visitors"] if a["visitors"] > 0 else 0.0
    if a["contrib"] < 0 or a["roi"] < ROI_OK:
        a["verdict"] = "阵地未达标"
    elif (a["contrib"] >= 0 and a["roi"] >= ROI_BAR and a["new_share"] >= CHAN_NEW_MIN
          and a["cvr"] >= CVR_BAR):
        a["verdict"] = "阵地达标"
    else:
        a["verdict"] = "阵地待优化"
    CH_AGG[ch] = a
TOT_GMV = sum(a["gmv"] for a in AGG.values())

wb = openpyxl.Workbook(); wb.remove(wb.active)

# ===== 1. 评估结论总览 =====
ws = wb.create_sheet("评估结论总览")
ws.cell(1, 1, f"{ENTITY} · 抖音焕新季新品拉新经营结果评估报告").font = TF
ws.merge_cells("A1:C1")
put(ws, 3, 1, "活动期天数", bold=True); put(ws, 3, 2, ACT_DAYS, fmt=INT)
put(ws, 4, 1, "SKU判定-费用ROI达标线", bold=True); put(ws, 4, 2, ROI_BAR, fmt="0.00")
put(ws, 5, 1, "SKU判定-费用ROI观察线", bold=True); put(ws, 5, 2, ROI_OK, fmt="0.00")
put(ws, 6, 1, "专项门槛-综合退款率上限", bold=True); put(ws, 6, 2, REFUND_CAP, fmt=PCT6)
put(ws, 7, 1, "专项门槛-新客净GMV占比下限", bold=True); put(ws, 7, 2, SKU_NEW_MIN, fmt=PCT6)
put(ws, 8, 1, "阵地判定-新客净GMV占比下限", bold=True); put(ws, 8, 2, CHAN_NEW_MIN, fmt=PCT6)
put(ws, 9, 1, "阵地判定-支付转化率下限", bold=True); put(ws, 9, 2, CVR_BAR, fmt=PCT6)
put(ws, 10, 1, "活动期起", bold=True); put(ws, 10, 2, ACT_START, fmt="yyyy-mm-dd")
put(ws, 11, 1, "活动期止", bold=True); put(ws, 11, 2, ACT_END, fmt="yyyy-mm-dd")
put(ws, 12, 1, "报告基准日", bold=True); put(ws, 12, 2, ACT_END, fmt="yyyy-mm-dd")
SUMCOL = {"订单GMV": "E", "退款GMV": "F", "净GMV": "G", "新客净GMV": "I", "访客": "M",
          "买家": "N", "货品成本": "P", "样品": "Q", "佣金": "R", "广告": "S", "补贴": "T",
          "投入": "U", "贡献": "V", "基线预期": "AB", "增量": "AC", "新客增量": "AH",
          "自然流量GMV": "AI"}
def S(col): return f"SUM({SKUSUM}!${col}$4:${col}$15)"
ov = [
 ("评估SKU数", (f"=COUNTA({SKUSUM}!$A$4:$A$15)", 12), INT, "12个焕新季新品SKU"),
 ("覆盖阵地数", (f"=COUNTA({CHAN}!$A$4:$A$6)", 3), INT, "直播/短视频/商城"),
 ("订单GMV合计", (f"={S('E')}", sum(a["gmv"] for a in AGG.values())), NUM2, "未扣退款"),
 ("退款GMV合计", (f"={S('F')}", sum(a["refund"] for a in AGG.values())), NUM2, "含部分退款"),
 ("净GMV合计", (f"={S('G')}", sum(a["net"] for a in AGG.values())), NUM2, "订单GMV−退款GMV"),
 ("新客净GMV合计", (f"={S('I')}", sum(a["newnet"] for a in AGG.values())), NUM2, "新客GMV−新客退款GMV"),
 ("新客净GMV占比", (f"={S('I')}/{S('G')}", sum(a["newnet"] for a in AGG.values()) / sum(a["net"] for a in AGG.values())), PCT6, "拉新结构门槛≥20%"),
 ("退款率合计", (f"={S('F')}/{S('E')}", sum(a["refund"] for a in AGG.values()) / TOT_GMV), PCT6, "专项门槛≤8.00%"),
 ("访客数合计", (f"={S('M')}", sum(a["visitors"] for a in AGG.values())), INT, "UV去重"),
 ("支付买家数合计", (f"={S('N')}", sum(a["buyers"] for a in AGG.values())), INT, "去重支付买家"),
 ("支付转化率", (f"={S('N')}/{S('M')}", sum(a["buyers"] for a in AGG.values()) / sum(a["visitors"] for a in AGG.values())), PCT6, "买家÷访客"),
 ("货品成本合计", (f"={S('P')}", sum(a["goods"] for a in AGG.values())), NUM2, "净GMV×成本率逐格核算"),
 ("拉新投入合计", (f"={S('U')}", sum(a["invest"] for a in AGG.values())), NUM2, "佣金+广告+样品+补贴"),
 ("贡献利润合计", (f"={S('V')}", sum(a["contrib"] for a in AGG.values())), NUM2, "净GMV−货品成本−投入"),
 ("贡献利润率", (f"={S('V')}/{S('G')}", sum(a["contrib"] for a in AGG.values()) / sum(a["net"] for a in AGG.values())), PCT6, "贡献利润÷净GMV"),
 ("综合费用ROI", (f"={S('G')}/{S('U')}", sum(a["net"] for a in AGG.values()) / sum(a["invest"] for a in AGG.values())), "0.00", "净GMV÷拉新投入"),
 ("基线预期净GMV合计", (f"={S('AB')}", sum(a["ab"] for a in AGG.values())), NUM2, "基线日均净GMV×20天"),
 ("增量GMV合计", (f"={S('AC')}", sum(a["ac"] for a in AGG.values())), NUM2, "净GMV−基线预期"),
 ("增量率", (f"={S('AC')}/{S('AB')}", sum(a["ac"] for a in AGG.values()) / sum(a["ab"] for a in AGG.values())), PCT6, "增量÷基线预期"),
 ("新客增量GMV合计", (f"={S('AH')}", sum(a["ah"] for a in AGG.values())), NUM2, "新客净GMV−新客基线预期"),
 ("自然流量订单GMV合计", (f"={S('AI')}", sum(a["ai"] for a in AGG.values())), NUM2, "来源=自然流量"),
 ("自然流量对照增幅", (f"=SUM({NEWC}!$K$4:$K$15)/SUM({NEWC}!$M$4:$M$15)-1",
   sum(a["ai"] for a in AGG.values()) / sum((float(s["b_order"]) / s["b_days"]) * ACT_DAYS for s in SKUS) - 1.0), PCT6, "自然GMV÷自然对照基准−1"),
]
TOT_GMV = sum(a["gmv"] for a in AGG.values())
for i, (name, (fml, exp), fmt, note) in enumerate(ov, 15):
    put(ws, i, 1, name, bold=True); put(ws, i, 2, (fml, exp), fmt=fmt); put(ws, i, 3, note)
# 专项门槛判定
put(ws, 38, 1, "专项经营门槛判定", bold=True); ws.merge_cells("A38:C38")
for j, h in enumerate(["门槛项", "判定", "实际值"], 1): put(ws, 39, j, h, bold=True, fill=HDR)
_sum_net = sum(a["net"] for a in AGG.values())
_sum_inv = sum(a["invest"] for a in AGG.values())
_sum_ref = sum(a["refund"] for a in AGG.values())
_sum_nnet = sum(a["newnet"] for a in AGG.values())
_sum_ac = sum(a["ac"] for a in AGG.values())
_sum_ah = sum(a["ah"] for a in AGG.values())
_sum_contrib = sum(a["contrib"] for a in AGG.values())
GATES = [
 ("贡献利润合计≥0", f"={S('V')}", _sum_contrib, NUM2,
  f"={S('V')}>=0", _sum_contrib >= 0),
 ("综合费用ROI≥1.20", f"={S('G')}/{S('U')}", _sum_net / _sum_inv, "0.00",
  f"={S('G')}/{S('U')}>={P_ROIB}", _sum_net / _sum_inv >= ROI_BAR),
 ("增量GMV合计>0", f"={S('AC')}", _sum_ac, NUM2,
  f"={S('AC')}", _sum_ac > 0),
 ("新客增量GMV合计>0", f"={S('AH')}", _sum_ah, NUM2,
  f"={S('AH')}", _sum_ah > 0),
 ("综合退款率≤8.00%", f"={S('F')}/{S('E')}", _sum_ref / TOT_GMV, PCT6,
  f"={S('F')}/{S('E')}<={P_REFC}", _sum_ref / TOT_GMV <= REFUND_CAP),
 ("新客净GMV占比≥20%", f"={S('I')}/{S('G')}", _sum_nnet / _sum_net, PCT6,
  f"={S('I')}/{S('G')}>={P_SKUN}", _sum_nnet / _sum_net >= SKU_NEW_MIN),
]
# 每门槛行：A=门槛名 B=实际值公式 C=判定IF公式
for i, (name, valf, valexp, fmt, cond, ok) in enumerate(GATES, 40):
    put(ws, i, 1, name)
    put(ws, i, 2, (valf, valexp), fmt=fmt)
    put(ws, i, 3, (f'=IF({cond[1:]},"达标","未达标")', "达标" if ok else "未达标"))
put(ws, 46, 1, "专项判定", bold=True)
put(ws, 46, 2, ('=IF(AND(C40="达标",C41="达标",C42="达标",C43="达标",C44="达标",C45="达标"),"达成经营门槛","未达成经营门槛")',
                "达成经营门槛" if all(g[4] and g[5] for g in GATES) else "未达成经营门槛"))
put(ws, 46, 3, "6项专项门槛全部满足方可判定达成", fmt=None)
# 判定分布
put(ws, 48, 1, "判定分布", bold=True); ws.merge_cells("A48:C48")
for j, h in enumerate(["层级", "档位", "SKU/阵地数"], 1): put(ws, 49, j, h, bold=True, fill=HDR)
dist_rows = [("SKU", "拉新达标", ('=COUNTIF({}!$AK$4:$AK$15,"拉新达标")'.format(SKUSUM),
              sum(1 for s in SKUS if s["verdict"] == "拉新达标")), INT),
             ("SKU", "拉新待优化", ('=COUNTIF({}!$AK$4:$AK$15,"拉新待优化")'.format(SKUSUM),
              sum(1 for s in SKUS if s["verdict"] == "拉新待优化")), INT),
             ("SKU", "拉新未达标", ('=COUNTIF({}!$AK$4:$AK$15,"拉新未达标")'.format(SKUSUM),
              sum(1 for s in SKUS if s["verdict"] == "拉新未达标")), INT),
             ("阵地", "阵地达标", ('=COUNTIF({}!$Q$4:$Q$6,"阵地达标")'.format(CHAN),
              sum(1 for c in CHANNELS if CH_AGG[c]["verdict"] == "阵地达标")), INT),
             ("阵地", "阵地待优化", ('=COUNTIF({}!$Q$4:$Q$6,"阵地待优化")'.format(CHAN),
              sum(1 for c in CHANNELS if CH_AGG[c]["verdict"] == "阵地待优化")), INT),
             ("阵地", "阵地未达标", ('=COUNTIF({}!$Q$4:$Q$6,"阵地未达标")'.format(CHAN),
              sum(1 for c in CHANNELS if CH_AGG[c]["verdict"] == "阵地未达标")), INT)]
for i, (lv, name, (fml, exp), fmt) in enumerate(dist_rows, 50):
    put(ws, i, 1, lv); put(ws, i, 2, name); put(ws, i, 3, (fml, exp), fmt=fmt)
put(ws, 56, 1, "SKU判定合计", bold=True); put(ws, 56, 3, ("=SUM(C50:C52)", 12), fmt=INT)
put(ws, 57, 1, "阵地判定合计", bold=True); put(ws, 57, 3, ("=SUM(C53:C55)", 3), fmt=INT)
autowidth(ws, {1: 22, 2: 26, 3: 60}); wrap_all(ws, 1)
# ===== 2. SKU阵地经营矩阵 =====
ws = wb.create_sheet("SKU阵地经营矩阵")
ws.cell(1, 1, "SKU×阵地经营矩阵（12SKU×3阵地=36行）").font = TF
ws.merge_cells("A1:U1")
MXH = ["SKU_ID", "阵地", "订单GMV", "退款GMV", "净GMV", "新客净GMV", "订单笔数", "新客订单笔数",
       "访客数UV", "支付买家数", "退款率", "新客净GMV占比", "支付转化率", "货品成本", "达人分佣",
       "千川广告消耗", "样品成本", "平台补贴", "拉新投入合计", "贡献利润", "费用ROI"]
for j, h in enumerate(MXH, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 32
MX_FMTS = {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: INT, 8: INT, 9: INT, 10: INT,
           11: PCT6, 12: PCT6, 13: PCT6, 14: NUM2, 15: NUM2, 16: NUM2, 17: NUM2, 18: NUM2,
           19: NUM2, 20: NUM2, 21: "0.00"}
mxrow = 4
for s in SKUS:
    sid = s["id"]
    for ch in CHANNELS:
        o = ORD[(sid, ch)]; cst = CST[(sid, ch)]
        key = f"{sid}|{ch}"
        gmv_f = float(o["gmv"]); ref_f = float(o["refund"]); net_f = gmv_f - ref_f
        nnet_f = float(o["new_gmv"]) - float(o["new_refund"])
        goods_f = xround2(net_f * s["crate"])
        comm_f = float(cst["comm"]); ads_f = float(cst["ads"]); smp_f = float(cst["sample"]); sub_f = float(cst["sub"])
        inv_f = ((comm_f + ads_f) + smp_f) + sub_f
        contrib_f = (net_f - goods_f) - inv_f
        r = mxrow; mxrow += 1
        vals = [
            sid, ch,
            (f'=VLOOKUP("{key}",{ORD_SNAP},8,FALSE)', gmv_f),
            (f'=VLOOKUP("{key}",{ORD_SNAP},11,FALSE)', ref_f),
            (f"=C{r}-D{r}", net_f),
            (f'=VLOOKUP("{key}",{ORD_SNAP},9,FALSE)-VLOOKUP("{key}",{ORD_SNAP},12,FALSE)', nnet_f),
            (f'=VLOOKUP("{key}",{ORD_SNAP},6,FALSE)', o["orders"]),
            (f'=VLOOKUP("{key}",{ORD_SNAP},7,FALSE)', o["new_orders"]),
            (f'=VLOOKUP("{key}",{ORD_SNAP},4,FALSE)', o["visitors"]),
            (f'=VLOOKUP("{key}",{ORD_SNAP},5,FALSE)', o["buyers"]),
            (f"=D{r}/MAX(C{r},1)", ref_f / max(gmv_f, 1.0)),
            (f"=F{r}/MAX(E{r},1)", nnet_f / max(net_f, 1.0)),
            (f"=J{r}/MAX(I{r},1)", float(o["buyers"]) / max(float(o["visitors"]), 1.0)),
            (f"=ROUND(E{r}*VLOOKUP($A{r},{SKU_SNAP},5,FALSE),2)", goods_f),
            (f'=VLOOKUP("{key}",{COST_SNAP},4,FALSE)', comm_f),
            (f'=VLOOKUP("{key}",{COST_SNAP},5,FALSE)', ads_f),
            (f'=VLOOKUP("{key}",{COST_SNAP},6,FALSE)', smp_f),
            (f'=VLOOKUP("{key}",{COST_SNAP},7,FALSE)', sub_f),
            (f"=O{r}+P{r}+Q{r}+R{r}", inv_f),
            (f"=E{r}-N{r}-S{r}", contrib_f),
            (f"=E{r}/MAX(S{r},1)", net_f / max(inv_f, 1.0)),
        ]
        for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=MX_FMTS.get(j))
autowidth(ws, {1: 10, 2: 10}); wrap_all(ws, 1); ws.freeze_panes = "C4"

# ===== 3. SKU经营汇总 =====
ws = wb.create_sheet("SKU经营汇总")
ws.cell(1, 1, "12个新品SKU经营汇总（判定=拉新达标/待优化/未达标）").font = TF
ws.merge_cells("A1:AK1")
SKH = ["SKU_ID", "品名", "类目", "活动售价", "订单GMV", "退款GMV", "净GMV", "退款率",
       "新客净GMV", "新客净GMV占比", "订单笔数", "新客订单笔数", "访客数UV", "支付买家数",
       "支付转化率", "货品成本", "样品成本", "达人分佣", "千川广告消耗", "平台补贴",
       "拉新投入合计", "贡献利润", "费用ROI", "成本费用率", "基线天数", "基线净GMV",
       "基线日均净GMV", "基线预期净GMV", "增量GMV", "增量率", "基线新客净GMV",
       "基线日均新客净GMV", "新客基线预期", "新客增量GMV", "自然流量订单GMV",
       "自然流量对照增幅", "SKU判定"]
for j, h in enumerate(SKH, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 46
SK_FMTS = {4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: PCT6, 9: NUM2, 10: PCT6, 11: INT, 12: INT,
           13: INT, 14: INT, 15: PCT6, 16: NUM2, 17: NUM2, 18: NUM2, 19: NUM2, 20: NUM2,
           21: NUM2, 22: NUM2, 23: "0.00", 24: PCT6, 25: INT, 26: NUM2, 27: NUM2, 28: NUM2,
           29: NUM2, 30: PCT6, 31: NUM2, 32: NUM2, 33: NUM2, 34: NUM2, 35: NUM2, 36: NUM2}
MXR = f"{MXS}!$4:$39"
def SF(col, r):
    rng = f"{MXS}!${col}$4:${col}$39"
    return f"=SUMIFS({rng},{MXS}!$A$4:$A$39,$A{r})"
def SF0(col, r):
    return SF(col, r)[1:]
for i, s in enumerate(SKUS):
    sid = s["id"]; a = AGG[sid]; r = 4 + i
    vals = [
        sid,
        (f"=VLOOKUP($A{r},{SKU_SNAP},2,FALSE)", s["name"]),
        (f"=VLOOKUP($A{r},{SKU_SNAP},3,FALSE)", s["cat"]),
        (f"=VLOOKUP($A{r},{SKU_SNAP},4,FALSE)", float(s["price"])),
        (SF("C", r), a["gmv"]), (SF("D", r), a["refund"]), (SF("E", r), a["net"]),
        (f"=F{r}/MAX(E{r},1)", a["refund"] / max(a["gmv"], 1.0)),
        (SF("F", r), a["newnet"]),
        (f"=I{r}/MAX(G{r},1)", a["newnet"] / max(a["net"], 1.0)),
        (SF("G", r), a["orders"]), (SF("H", r), a["new_orders"]),
        (SF("I", r), a["visitors"]), (SF("J", r), a["buyers"]),
        (f"=N{r}/MAX(M{r},1)", a["buyers"] / max(a["visitors"], 1.0)),
        (SF("N", r), a["goods"]), (SF("Q", r), a["sample"]), (SF("O", r), a["comm"]),
        (SF("P", r), a["ads"]), (SF("R", r), a["sub"]),
        (SF("S", r), a["invest"]), (SF("T", r), a["contrib"]),
        (f"=G{r}/MAX(U{r},1)", a["net"] / max(a["invest"], 1.0)),
        (f"=U{r}/MAX(G{r},1)", a["invest"] / max(a["net"], 1.0)),
        (f"=VLOOKUP($A{r},{BASE_SNAP},3,FALSE)", s["b_days"]),
        (f"=VLOOKUP($A{r},{BASE_SNAP},4,FALSE)-VLOOKUP($A{r},{BASE_SNAP},5,FALSE)", a["z"]),
        (f"=Z{r}/MAX(Y{r},1)", a["z"] / s["b_days"]),
        (f"=AA{r}*{P_DAYS}", a["aa"] * ACT_DAYS),
        (f"=G{r}-AB{r}", a["net"] - a["ab"]),
        (f"=AC{r}/MAX(AB{r},1)", a["ac"] / max(a["ab"], 1.0)),
        (f"=VLOOKUP($A{r},{BASE_SNAP},6,FALSE)-VLOOKUP($A{r},{BASE_SNAP},7,FALSE)", a["ae"]),
        (f"=AE{r}/MAX(Y{r},1)", a["af"]),
        (f"=AF{r}*{P_DAYS}", a["af"] * ACT_DAYS),
        (f"=I{r}-AG{r}", a["newnet"] - a["ag"]),
        (f"=SUMIFS({SNAP}!$C$114:$C$149,{SNAP}!$A$114:$A$149,$A{r},{SNAP}!$B$114:$B$149,\"自然流量\")", a["ai"]),
        (f"=AI{r}/MAX(VLOOKUP($A{r},{BASE_SNAP},4,FALSE)/MAX(Y{r},1)*{P_DAYS},1)-1", a["aj"]),
        (f'=IF(OR(V{r}<0,W{r}<{P_ROIO}),"拉新未达标",IF(AND(V{r}>=0,W{r}>={P_ROIB},AC{r}>0,AH{r}>0),"拉新达标","拉新待优化"))', s["verdict"]),
    ]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=SK_FMTS.get(j))
autowidth(ws, {1: 10, 2: 40, 3: 10}); wrap_all(ws, 1); ws.freeze_panes = "C4"
# ===== 4. 阵地经营拆解 =====
ws = wb.create_sheet("阵地经营拆解")
ws.cell(1, 1, "直播/短视频/商城 3阵地经营拆解").font = TF
ws.merge_cells("A1:Q1")
CHH = ["阵地", "订单GMV", "退款GMV", "净GMV", "新客净GMV", "新客净GMV占比", "订单笔数",
       "新客订单笔数", "访客数UV", "支付买家数", "支付转化率", "客单价", "货品成本",
       "拉新投入合计", "贡献利润", "费用ROI", "阵地判定"]
for j, h in enumerate(CHH, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 32
CH_FMTS = {2: NUM2, 3: NUM2, 4: NUM2, 5: NUM2, 6: PCT6, 7: INT, 8: INT, 9: INT, 10: INT,
           11: PCT6, 12: NUM2, 13: NUM2, 14: NUM2, 15: NUM2, 16: "0.00"}
def CF(col, r):
    rng = f"{MXS}!${col}$4:${col}$39"
    return f"=SUMIFS({rng},{MXS}!$B$4:$B$39,$A{r})"
for k, ch in enumerate(CHANNELS):
    a = CH_AGG[ch]; r = 4 + k
    vals = [
        ch,
        (CF("C", r), a["gmv"]), (CF("D", r), a["refund"]), (CF("E", r), a["net"]),
        (CF("F", r), a["newnet"]),
        (f"=E{r}/MAX(D{r},1)", a["newnet"] / max(a["net"], 1.0)),
        (CF("G", r), a["orders"]), (CF("H", r), a["new_orders"]),
        (CF("I", r), a["visitors"]), (CF("J", r), a["buyers"]),
        (f"=J{r}/MAX(I{r},1)", a["buyers"] / max(a["visitors"], 1.0)),
        (f"=B{r}/MAX(G{r},1)", a["gmv"] / max(a["orders"], 1.0)),
        (CF("N", r), a["goods"]), (CF("S", r), a["invest"]),
        (CF("T", r), a["contrib"]),
        (f"=D{r}/MAX(N{r},1)", a["net"] / max(a["invest"], 1.0)),
        (f'=IF(OR(O{r}<0,P{r}<{P_ROIO}),"阵地未达标",IF(AND(O{r}>=0,P{r}>={P_ROIB},F{r}>={P_CHANN},K{r}>={P_CVRB}),"阵地达标","阵地待优化"))', a["verdict"]),
    ]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=CH_FMTS.get(j))
# 合计行
tr = 7
tot = dict(gmv=sum(a["gmv"] for a in CH_AGG.values()), refund=sum(a["refund"] for a in CH_AGG.values()),
           net=sum(a["net"] for a in CH_AGG.values()), newnet=sum(a["newnet"] for a in CH_AGG.values()),
           orders=sum(a["orders"] for a in CH_AGG.values()), new_orders=sum(a["new_orders"] for a in CH_AGG.values()),
           visitors=sum(a["visitors"] for a in CH_AGG.values()), buyers=sum(a["buyers"] for a in CH_AGG.values()),
           goods=sum(a["goods"] for a in CH_AGG.values()), invest=sum(a["invest"] for a in CH_AGG.values()),
           contrib=sum(a["contrib"] for a in CH_AGG.values()))
put(ws, tr, 1, "合计", bold=True)
for col, key in [("B", "gmv"), ("C", "refund"), ("D", "net"), ("E", "newnet"), ("G", "orders"),
                 ("H", "new_orders"), ("I", "visitors"), ("J", "buyers"), ("M", "goods"),
                 ("N", "invest"), ("O", "contrib")]:
    put(ws, tr, ord(col) - 64, (f"=SUM({col}4:{col}6)", tot[key]), fmt=CH_FMTS.get(ord(col) - 64))
put(ws, tr, 6, (f"=E{tr}/MAX(D{tr},1)", tot["newnet"] / max(tot["net"], 1.0)), fmt=PCT6)
put(ws, tr, 11, (f"=J{tr}/MAX(I{tr},1)", tot["buyers"] / max(tot["visitors"], 1.0)), fmt=PCT6)
put(ws, tr, 12, (f"=B{tr}/MAX(G{tr},1)", tot["gmv"] / max(tot["orders"], 1.0)), fmt=NUM2)
put(ws, tr, 16, (f"=D{tr}/MAX(N{tr},1)", tot["net"] / max(tot["invest"], 1.0)), fmt="0.00")
put(ws, tr, 17, "—")
autowidth(ws, {1: 10}); wrap_all(ws, 1); ws.freeze_panes = "B4"

# ===== 5. 新客增量对照 =====
ws = wb.create_sheet("新客增量对照")
ws.cell(1, 1, "12SKU新客增量GMV与自然流量对照").font = TF
ws.merge_cells("A1:O1")
NCH = ["SKU_ID", "品名", "新客订单笔数", "新客净GMV", "新客净GMV占比", "基线新客净GMV",
       "基线天数", "基线日均新客净GMV", "新客基线预期", "新客增量GMV", "自然流量订单GMV",
       "基线日均订单GMV", "自然对照基准", "自然流量对照增幅", "新客订单占比"]
for j, h in enumerate(NCH, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
NC_FMTS = {3: INT, 4: NUM2, 5: PCT6, 6: NUM2, 7: INT, 8: NUM2, 9: NUM2, 10: NUM2,
           11: NUM2, 12: NUM2, 13: NUM2, 14: PCT6, 15: PCT6}
for i, s in enumerate(SKUS):
    sid = s["id"]; a = AGG[sid]; r = 4 + i
    bo_f = float(s["b_order"]); bd = s["b_days"]
    vals = [
        sid,
        (f"=VLOOKUP($A{r},{SKU_SNAP},2,FALSE)", s["name"]),
        (SF("H", r), a["new_orders"]),
        (SF("F", r), a["newnet"]),
        (f"=D{r}/MAX({SF0('E', r)},1)", a["newnet"] / max(a["net"], 1.0)),
        (f"=VLOOKUP($A{r},{BASE_SNAP},6,FALSE)-VLOOKUP($A{r},{BASE_SNAP},7,FALSE)", a["ae"]),
        (f"=VLOOKUP($A{r},{BASE_SNAP},3,FALSE)", bd),
        (f"=F{r}/MAX(G{r},1)", a["af"]),
        (f"=H{r}*{P_DAYS}", a["af"] * ACT_DAYS),
        (f"=D{r}-I{r}", a["newnet"] - a["ag"]),
        (f"=SUMIFS({SNAP}!$C$114:$C$149,{SNAP}!$A$114:$A$149,$A{r},{SNAP}!$B$114:$B$149,\"自然流量\")", a["ai"]),
        (f"=VLOOKUP($A{r},{BASE_SNAP},4,FALSE)/MAX(G{r},1)", bo_f / bd),
        (f"=L{r}*{P_DAYS}", (bo_f / bd) * ACT_DAYS),
        (f"=K{r}/MAX(M{r},1)-1", a["ai"] / max((bo_f / bd) * ACT_DAYS, 1.0) - 1.0),
        (f"=C{r}/MAX({SF0('G', r)},1)", a["new_orders"] / max(a["orders"], 1.0)),
    ]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NC_FMTS.get(j))
autowidth(ws, {1: 10, 2: 40}); wrap_all(ws, 1); ws.freeze_panes = "C4"
# ===== 6. 经营底稿（输入快照，纯数值无公式）=====
ws = wb.create_sheet("经营底稿")
ws.cell(1, 1, "经营底稿：SKU档案/订单汇总/拉新成本/新品基线/流量来源 输入快照").font = TF
ws.merge_cells("A1:L1")
ws.cell(3, 1, "本表为附件02-04数据的工作底稿快照；交付物公式以本表为唯一取数源，金额单位元。")
def dput(ws, r, c, v, fmt=None):
    cc = ws.cell(r, c); cc.value = v
    if fmt: cc.number_format = fmt
    cc.alignment = Alignment(wrap_text=True, vertical="center")
    return cc
# --- SKU参数块 A6:E17 ---
for j, h in enumerate(["SKU_ID", "品名", "类目", "活动售价", "货品成本率"], 1):
    put(ws, 5, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS):
    r = 6 + i
    dput(ws, r, 1, s["id"]); dput(ws, r, 2, s["name"]); dput(ws, r, 3, s["cat"])
    dput(ws, r, 4, f2(s["price"]), NUM2); dput(ws, r, 5, s["crate"], "0.00")
# --- 订单汇总块 A21:L56 ---
for j, h in enumerate(["键", "SKU_ID", "阵地", "访客数UV", "支付买家数", "订单笔数", "新客订单笔数",
                       "订单GMV", "新客GMV", "退款笔数", "退款GMV", "新客退款GMV"], 1):
    put(ws, 20, j, h, bold=True, fill=HDR)
for i, r_ in enumerate(ORDER_ROWS):
    r = 21 + i
    dput(ws, r, 1, f'{r_["sku"]}|{r_["ch"]}'); dput(ws, r, 2, r_["sku"]); dput(ws, r, 3, r_["ch"])
    dput(ws, r, 4, r_["visitors"], INT); dput(ws, r, 5, r_["buyers"], INT)
    dput(ws, r, 6, r_["orders"], INT); dput(ws, r, 7, r_["new_orders"], INT)
    dput(ws, r, 8, f2(r_["gmv"]), NUM2); dput(ws, r, 9, f2(r_["new_gmv"]), NUM2)
    dput(ws, r, 10, r_["ref_orders"], INT); dput(ws, r, 11, f2(r_["refund"]), NUM2)
    dput(ws, r, 12, f2(r_["new_refund"]), NUM2)
# --- 成本块 A60:G95 ---
for j, h in enumerate(["键", "SKU_ID", "阵地", "达人分佣", "千川广告消耗", "样品成本", "平台补贴"], 1):
    put(ws, 59, j, h, bold=True, fill=HDR)
for i, r_ in enumerate(COST_ROWS):
    r = 60 + i
    dput(ws, r, 1, f'{r_["sku"]}|{r_["ch"]}'); dput(ws, r, 2, r_["sku"]); dput(ws, r, 3, r_["ch"])
    dput(ws, r, 4, f2(r_["comm"]), NUM2); dput(ws, r, 5, f2(r_["ads"]), NUM2)
    dput(ws, r, 6, f2(r_["sample"]), NUM2); dput(ws, r, 7, f2(r_["sub"]), NUM2)
# --- 基线块 A99:G110 ---
for j, h in enumerate(["SKU_ID", "上市日期", "基线天数", "基线订单GMV", "基线退款GMV", "基线新客GMV", "基线新客退款GMV"], 1):
    put(ws, 98, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS):
    r = 99 + i
    dput(ws, r, 1, s["id"]); dput(ws, r, 2, s["launch"], "yyyy-mm-dd")
    dput(ws, r, 3, s["b_days"], INT); dput(ws, r, 4, f2(s["b_order"]), NUM2)
    dput(ws, r, 5, f2(s["b_refund"]), NUM2); dput(ws, r, 6, f2(s["b_new_gmv"]), NUM2)
    dput(ws, r, 7, f2(s["b_new_refund"]), NUM2)
# --- 流量来源块 A114:E149 ---
for j, h in enumerate(["SKU_ID", "流量来源", "订单GMV", "订单笔数", "新客订单笔数"], 1):
    put(ws, 113, j, h, bold=True, fill=HDR)
for i, r_ in enumerate(SRC_ROWS):
    r = 114 + i
    dput(ws, r, 1, r_["sku"]); dput(ws, r, 2, r_["src"])
    dput(ws, r, 3, f2(r_["gmv"]), NUM2); dput(ws, r, 4, r_["orders"], INT)
    dput(ws, r, 5, r_["new_orders"], INT)
ws.freeze_panes = "A6"
# ===== 7. 统计与核验 =====
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, "统计闭合与勾稽核验（所有差异必须为0）").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左值", "右值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
# 精确期望值（与evaluator flatten行优先顺序一致）
def mxv(s, ch):
    o = ORD[(s["id"], ch)]; c = CST[(s["id"], ch)]
    net_f = float(o["gmv"]) - float(o["refund"])
    nnet_f = float(o["new_gmv"]) - float(o["new_refund"])
    goods_f = xround2(net_f * s["crate"])
    inv_f = ((float(c["comm"]) + float(c["ads"])) + float(c["sample"])) + float(c["sub"])
    return dict(gmv=float(o["gmv"]), refund=float(o["refund"]), net=net_f, newnet=nnet_f,
                goods=goods_f, comm=float(c["comm"]), ads=float(c["ads"]),
                sample=float(c["sample"]), sub=float(c["sub"]), invest=inv_f,
                contrib=(net_f - goods_f) - inv_f,
                orders=o["orders"], new_orders=o["new_orders"],
                visitors=o["visitors"], buyers=o["buyers"])
MXV = [mxv(s, ch) for s in SKUS for ch in CHANNELS]
SM = lambda key: sum(v[key] for v in MXV)
sum_ord_gmv = sum(float(r["gmv"]) for r in ORDER_ROWS)
sum_ord_refund = sum(float(r["refund"]) for r in ORDER_ROWS)
sum_ord_orders = sum(r["orders"] for r in ORDER_ROWS)
sum_ord_new_orders = sum(r["new_orders"] for r in ORDER_ROWS)
sum_src_gmv = sum(float(r["gmv"]) for r in SRC_ROWS)
sum_src_orders = sum(r["orders"] for r in SRC_ROWS)
sum_src_new_orders = sum(r["new_orders"] for r in SRC_ROWS)
_cost_flat = []
for r_ in COST_ROWS:
    _cost_flat += [float(r_["comm"]), float(r_["ads"]), float(r_["sample"]), float(r_["sub"])]
sum_cost_all = sum(_cost_flat)
sum_sku_net = sum(a["net"] for a in AGG.values())
sum_sku_contrib = sum(a["contrib"] for a in AGG.values())
sum_sku_invest = sum(a["invest"] for a in AGG.values())
sum_chan_net = sum(CH_AGG[ch]["net"] for ch in CHANNELS)
_mx_cost_flat = []
for _v in MXV:
    _mx_cost_flat += [_v["comm"], _v["ads"], _v["sample"], _v["sub"]]
sum_mx_cost_all = sum(_mx_cost_flat)
sum_ac = sum(a["net"] - a["ab"] for a in AGG.values())
sum_ac_r = sum(a["net"] for a in AGG.values()) - sum(a["ab"] for a in AGG.values())
sum_ah = sum(a["newnet"] - a["ag"] for a in AGG.values())
sum_ah_r = sum(a["newnet"] for a in AGG.values()) - sum(a["ag"] for a in AGG.values())
CHECKS = [
 ("SKU×阵地矩阵行数", f"=COUNTA({MXS}!$A$4:$A$39)", 36, "=36", 36, INT, "12SKU×3阵地"),
 ("订单汇总快照行数", f"=COUNTA({SNAP}!$A$21:$A$56)", 36, "=36", 36, INT, "36个SKU×阵地键"),
 ("成本快照行数", f"=COUNTA({SNAP}!$A$60:$A$95)", 36, "=36", 36, INT, "36个SKU×阵地键"),
 ("流量来源快照行数", f"=COUNTA({SNAP}!$A$114:$A$149)", 36, "=36", 36, INT, "12SKU×3来源"),
 ("基线快照行数", f"=COUNTA({SNAP}!$A$99:$A$110)", 12, "=12", 12, INT, "12个SKU基线"),
 ("SKU档案行数", f"=COUNTA({SNAP}!$A$6:$A$17)", 12, "=12", 12, INT, "12个SKU档案"),
 ("订单GMV勾稽(订单汇总=流量来源)", f"=SUM({SNAP}!$H$21:$H$56)", sum_ord_gmv,
  f"=SUM({SNAP}!$C$114:$C$149)", sum_src_gmv, NUM2, "同一SKU三阵地订单GMV合计=三来源GMV合计"),
 ("订单笔数勾稽(订单汇总=流量来源)", f"=SUM({SNAP}!$F$21:$F$56)", float(sum_ord_orders),
  f"=SUM({SNAP}!$D$114:$D$149)", float(sum_src_orders), NUM2, "订单笔数两口径一致"),
 ("新客订单笔数勾稽", f"=SUM({SNAP}!$G$21:$G$56)", float(sum_ord_new_orders),
  f"=SUM({SNAP}!$E$114:$E$149)", float(sum_src_new_orders), NUM2, "新客订单笔数两口径一致"),
 ("退款GMV勾稽(底稿=矩阵)", f"=SUM({SNAP}!$K$21:$K$56)", sum_ord_refund,
  f"=SUM({MXS}!$D$4:$D$39)", SM("refund"), NUM2, "退款GMV逐行一致"),
 ("净GMV勾稽(矩阵=SKU汇总)", f"=SUM({MXS}!$E$4:$E$39)", SM("net"),
  f"=SUM({SKUSUM}!$G$4:$G$15)", sum_sku_net, NUM2, "SUMIFS聚合=矩阵逐行加总"),
 ("拉新投入勾稽(矩阵=SKU汇总)", f"=SUM({MXS}!$S$4:$S$39)", SM("invest"),
  f"=SUM({SKUSUM}!$U$4:$U$15)", sum_sku_invest, NUM2, "四项成本合计两级一致"),
 ("贡献利润勾稽(矩阵=SKU汇总)", f"=SUM({MXS}!$T$4:$T$39)", SM("contrib"),
  f"=SUM({SKUSUM}!$V$4:$V$15)", sum_sku_contrib, NUM2, "贡献利润两级一致"),
 ("阵地净GMV合计=SKU净GMV合计", f"=SUM({CHAN}!$D$4:$D$6)", sum_chan_net,
  f"=SUM({SKUSUM}!$G$4:$G$15)", sum_sku_net, NUM2, "阵地合计=SKU合计"),
 ("SKU判定分布合计", f"=SUM({OV}!$C$50:$C$52)", 12.0, "=12", 12, INT, "三档互斥合计=12SKU"),
 ("阵地判定分布合计", f"=SUM({OV}!$C$53:$C$55)", 3.0, "=3", 3, INT, "三档互斥合计=3阵地"),
 ("增量GMV勾稽", f"=SUM({SKUSUM}!$AC$4:$AC$15)", sum_ac,
  f"=SUM({SKUSUM}!$G$4:$G$15)-SUM({SKUSUM}!$AB$4:$AB$15)", sum_ac_r, NUM2, "增量=净GMV-基线预期"),
 ("新客增量GMV勾稽", f"=SUM({SKUSUM}!$AH$4:$AH$15)", sum_ah,
  f"=SUM({SKUSUM}!$I$4:$I$15)-SUM({SKUSUM}!$AG$4:$AG$15)", sum_ah_r, NUM2, "新客增量=新客净GMV-新客基线预期"),
 ("成本快照总额勾稽", f"=SUM({SNAP}!$D$60:$G$95)", sum_cost_all,
  f"=SUM({MXS}!$O$4:$R$39)", sum_mx_cost_all, NUM2,
  "底稿四列成本合计=矩阵佣金+广告+样品+补贴"),
]
for i, (name, lf, lexp, rf, rexp, fmt, note) in enumerate(CHECKS, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, (lf, lexp), fmt=fmt)
    if rf.startswith("=") and not rf.startswith("=="):
        put(ws, i, 3, (rf, rexp), fmt=fmt)
    else:
        put(ws, i, 3, rexp, fmt=fmt)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0.0), fmt=NUM2)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.005,"通过","失败")', "通过"))
    put(ws, i, 6, note)
notes = [
 "勾稽要求：分项合计=合计；订单汇总=流量来源合计；阵地合计=SKU合计；所有差异必须为0。",
 "判定分布互斥：SKU三档合计=12，阵地三档合计=3，专项门槛6项全部满足=达成经营门槛。",
 "增量GMV=活动期净GMV−基线日均净GMV×20天；新客增量GMV=活动期新客净GMV−基线日均新客净GMV×20天。",
 "自然流量对照：自然流量订单GMV vs 基线日均订单GMV×20天，用于区分活动拉动与自然增长。",
]
for k, n in enumerate(notes, 4 + len(CHECKS) + 1):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [30, 16, 16, 10, 8, 52]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "抖音焕新季新品拉新经营结果评估报告.xlsx")
save_cached(wb, out)
print("saved", out)

# ---------- stats.json ----------
TOT = dict(
    order_gmv=sum_ord_gmv, refund_gmv=sum_ord_refund, net_gmv=sum_sku_net,
    new_gmv=float(sum(r["new_gmv"] for r in ORDER_ROWS)),
    new_refund=float(sum(r["new_refund"] for r in ORDER_ROWS)),
    new_net_gmv=sum(a["newnet"] for a in AGG.values()),
    orders=sum_ord_orders, new_orders=sum_ord_new_orders,
    visitors=sum(r["visitors"] for r in ORDER_ROWS), buyers=sum(r["buyers"] for r in ORDER_ROWS),
    goods=sum(a["goods"] for a in AGG.values()), comm=sum(a["comm"] for a in AGG.values()),
    ads=sum(a["ads"] for a in AGG.values()), sample=sum(a["sample"] for a in AGG.values()),
    sub=sum(a["sub"] for a in AGG.values()), invest=sum_sku_invest,
    contrib=sum_sku_contrib,
    roi=sum_sku_net / sum_sku_invest, refund_rate=sum_ord_refund / sum_ord_gmv,
    new_share=sum(a["newnet"] for a in AGG.values()) / sum_sku_net,
    cvr=sum(r["buyers"] for r in ORDER_ROWS) / sum(r["visitors"] for r in ORDER_ROWS),
    base_expected_net=sum(a["ab"] for a in AGG.values()),
    inc_total=sum_ac_r, inc_rate=sum_ac_r / sum(a["ab"] for a in AGG.values()),
    base_expected_new=sum(a["ag"] for a in AGG.values()),
    new_inc_total=sum_ah_r,
    nat_gmv=sum(a["ai"] for a in AGG.values()),
    nat_base=sum((float(s["b_order"]) / s["b_days"]) * ACT_DAYS for s in SKUS),
)
TOT["nat_chg"] = TOT["nat_gmv"] / TOT["nat_base"] - 1.0 if TOT["nat_base"] else 0.0
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY,
 "activity": {"name": "抖音母婴焕新季新品拉新专项", "start": ACT_START.isoformat(),
              "end": ACT_END.isoformat(), "days": ACT_DAYS, "platform": "抖音",
              "channels": CHANNELS, "sku_count": len(SKUS),
              "categories": {"辅食": 4, "洗护": 4, "喂养器具": 4}},
 "totals": {k: (round(v, 6) if isinstance(v, float) else v) for k, v in TOT.items()},
 "sku_verdicts": {k: CNT_VERDICT.get(k, 0) for k in ["拉新达标", "拉新待优化", "拉新未达标"]},
 "channel_verdicts": {ch: CH_AGG[ch]["verdict"] for ch in CHANNELS},
 "channel_metrics": {ch: {"net_gmv": CH_AGG[ch]["net"], "contrib": CH_AGG[ch]["contrib"],
                          "roi": CH_AGG[ch]["roi"], "new_share": CH_AGG[ch]["new_share"],
                          "cvr": CH_AGG[ch]["cvr"]} for ch in CHANNELS},
 "gates": {"贡献利润≥0": _sum_contrib >= 0, "综合ROI≥1.20": sum_sku_net / sum_sku_invest >= ROI_BAR,
           "增量GMV>0": sum_ac_r > 0, "新客增量GMV>0": sum_ah_r > 0,
           "退款率≤8%": TOT["refund_rate"] <= REFUND_CAP,
           "新客净GMV占比≥20%": TOT["new_share"] >= SKU_NEW_MIN,
           "专项判定": "达成经营门槛" if all(g[5] for g in GATES) else "未达成经营门槛"},
 "thresholds": {"roi_bar": ROI_BAR, "roi_ok": ROI_OK, "refund_cap": REFUND_CAP,
                "sku_new_min": SKU_NEW_MIN, "chan_new_min": CHAN_NEW_MIN, "cvr_bar": CVR_BAR,
                "act_days": ACT_DAYS},
 "per_sku": [{"id": s["id"], "name": s["name"], "cat": s["cat"],
              "net_gmv": s["net_sum"], "new_net_gmv": float(s["new_net"]),
              "invest": s["invest"], "contrib": s["contrib"], "roi": s["roi"],
              "inc_gmv": s["inc"], "new_inc_gmv": s["new_inc"],
              "refund_rate": s["refund_rate"], "new_share": s["new_share"],
              "verdict": s["verdict"]} for s in SKUS],
 "attachments": ["附件01_拉新评估任务书与口径规则.xlsx", "附件02_SKU档案与新品基线台账.xlsx",
                 "附件03_订单经营汇总台账.xlsx", "附件04_流量来源与拉新成本台账.xlsx",
                 "附件05_经营门槛与判定规则矩阵.xlsx"],
 "deliverable": "抖音焕新季新品拉新经营结果评估报告.xlsx",
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")


