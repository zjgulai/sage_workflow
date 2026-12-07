#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467601833764 私域社群召回增量评估（企微社群+社群券，实验/对照，基线期+评估期）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random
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

TID = "7709037467601833764"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
RECALL_DATE = date(2026, 11, 16)          # 企微社群触达执行日=评估期起点
BASE_START, BASE_END = date(2026, 10, 17), date(2026, 11, 15)   # 基线期30天
EVAL_START, EVAL_END = date(2026, 11, 16), date(2026, 12, 15)   # 评估期30天
CUTOFF = date(2026, 12, 16)               # 数据冻结/评估基准日
MARGIN = Decimal("0.45")                  # 增量毛利率
SEAT_COST = Decimal("3.00")               # 坐席成本/成功触达（元）
FIXED_COST = Decimal("600.00")            # 社群活动固定成本（元），按实验组人数分摊
N_T, N_C = 20, 20                         # 每分层实验/对照人数
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xround(v, n):
    return float(Decimal(str(v)).quantize(Decimal(1).scaleb(-int(n)), rounding=ROUND_HALF_UP))
def f2(x): return float(money(x))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 分层：3失活层 × 2券档 = 6分层；每分层40人（实验20+对照20）
LAYERS = [("L1", "轻度沉睡", 90, 179), ("L2", "中度沉睡", 180, 299), ("L3", "深度沉睡", 300, 400)]
COUPONS = [("20元券", 20), ("50元券", 50)]
STRATA = [(l[0], c[0]) for l in LAYERS for c in COUPONS]
GROUPS = ["实验组", "对照组"]
LAYER_NAME = {l[0]: l[1] for l in LAYERS}
CPN_FACE = {c[0]: c[1] for c in COUPONS}
# 生成参数 per stratum：(基线复购率, 对照评估复购率, 实验评估复购率, 券使用率, 触达成功率)
GEN = {
 ("L1","20元券"): (0.15, 0.15, 0.27, 0.70, 0.94),
 ("L1","50元券"): (0.15, 0.15, 0.32, 0.84, 0.93),
 ("L2","20元券"): (0.10, 0.10, 0.22, 0.70, 0.95),
 ("L2","50元券"): (0.10, 0.10, 0.27, 0.84, 0.94),
 ("L3","20元券"): (0.07, 0.06, 0.17, 0.70, 0.95),
 ("L3","50元券"): (0.07, 0.06, 0.28, 0.84, 0.93),
}
FAIL_REASONS = ["客户关闭社群消息通知", "客户已退出社群", "客户账号异常无法触达"]
LEVELS = ["普通会员", "银卡会员", "金卡会员"]
LEVEL_W = [62, 28, 10]

# ---------------- 客户与订单生成（固定种子，可复算） ----------------
rng = random.Random(42)
customers, orders, touches, coupons = [], [], [], []
_oid = 0
def next_oid():
    global _oid
    _oid += 1
    return f"BB-{_oid:04d}"

def rand_date(lo, hi):
    return lo + timedelta(days=rng.randint(0, (hi - lo).days))

def gen_orders(c, window, n_target_prob, amt_lo, amt_hi):
    """按概率决定是否复购；复购后1~2笔订单。返回订单dict列表。"""
    out = []
    if rng.random() >= n_target_prob:
        return out
    n = 1 + (1 if rng.random() < 0.16 else 0)
    lo, hi = (BASE_START, BASE_END) if window == "基线期" else (EVAL_START, EVAL_END)
    for _ in range(n):
        amt = round(rng.uniform(amt_lo, amt_hi), 2)
        out.append(dict(oid=next_oid(), cid=c["id"], layer=c["layer"], cpn=c["coupon"],
                        group=c["group"], window=window, odate=rand_date(lo, hi),
                        amount=amt, disc=0.0, cpn_flag="否"))
    return out

cid = 0
for layer, lname, lmin, lmax in LAYERS:
    for coupon, face in COUPONS:
        p_base, p_ctrl, p_treat, p_use, p_touch = GEN[(layer, coupon)]
        members = []
        for _ in range(N_T + N_C):
            cid += 1
            dorm = rng.randint(lmin, lmax)
            members.append(dict(
                id=f"C-{cid:03d}", layer=layer, layer_name=lname, coupon=coupon, face=face,
                dormancy=dorm, last_buy=RECALL_DATE - timedelta(days=dorm),
                level=rng.choices(LEVELS, weights=LEVEL_W, k=1)[0],
                community=f"G{rng.randint(1,8):02d}",
                hist_orders=rng.randint(1, 9), hist_spend=round(rng.uniform(160, 460) * rng.randint(1, 9), 2),
                group=None, touch_ok=0, touch_date=None, fail_reason="",
                coupon_used=False, coupon_order=None))
        # 层内随机对半分：shuffle 后前N_T为实验组
        idx = list(range(len(members)))
        rng.shuffle(idx)
        exp_idx = set(idx[:N_T])
        for i, m in enumerate(members):
            m["group"] = "实验组" if i in exp_idx else "对照组"
        for m in members:
            customers.append(m)
            # 基线期订单（自然复购基线）
            m["base_orders"] = gen_orders(m, "基线期", p_base, 120, 580)
            orders.extend(m["base_orders"])
            # 评估期订单
            if m["group"] == "实验组":
                m["touch_ok"] = 1 if rng.random() < p_touch else 0
                m["touch_date"] = RECALL_DATE + timedelta(days=rng.randint(0, 2))
                if not m["touch_ok"]:
                    m["fail_reason"] = rng.choice(FAIL_REASONS)
                p_eval = p_treat if m["touch_ok"] else p_treat * 0.35
                m["eval_orders"] = gen_orders(m, "评估期", p_eval, 130, 620)
            else:
                m["eval_orders"] = gen_orders(m, "评估期", p_ctrl, 130, 620)
            orders.extend(m["eval_orders"])
            # 券使用：实验组且有评估期订单时按概率核销（用在首笔评估订单）
            if m["group"] == "实验组" and m["eval_orders"] and rng.random() < p_use:
                o = m["eval_orders"][0]
                o["disc"] = float(m["face"]); o["cpn_flag"] = "是"
                m["coupon_used"] = True; m["coupon_order"] = o["oid"]

# 触达台账（仅实验组120条）
for m in customers:
    if m["group"] != "实验组":
        continue
    touches.append(dict(tid=f"TD-{len(touches)+1:03d}", cid=m["id"], community=m["community"],
                        tdate=m["touch_date"], method="社群公告+私聊券提醒",
                        result="成功" if m["touch_ok"] else "失败", reason=m["fail_reason"] or "—",
                        agent=f"KF-{m['community'][1:]}"))
# 券台账（仅实验组120张）
for m in customers:
    if m["group"] != "实验组":
        continue
    used = m["coupon_used"]
    uo = next((o for o in m["eval_orders"] if o["oid"] == m["coupon_order"]), None) if used else None
    coupons.append(dict(qid=f"QP-{len(coupons)+1:03d}", cid=m["id"], face=m["face"],
                        idate=m["touch_date"], channel="企微社群券",
                        status="已核销" if used else "未核销",
                        order=(uo["oid"] if uo else "—"), udate=(uo["odate"] if uo else None)))

# ---------------- 客户级聚合 ----------------
for m in customers:
    m["base_n"] = len(m["base_orders"])
    m["eval_n"] = len(m["eval_orders"])
    m["base_rep"] = 1 if m["base_n"] > 0 else 0
    m["eval_rep"] = 1 if m["eval_n"] > 0 else 0
    m["coupon_face"] = m["face"] if m["group"] == "实验组" else 0
    m["coupon_amt"] = float(m["face"]) if (m["group"] == "实验组" and m["coupon_used"]) else 0.0
    m["touch_flag"] = 1 if (m["group"] == "实验组" and m["touch_ok"]) else 0
    m["eval_gmv"] = round(sum(o["amount"] for o in m["eval_orders"]), 2)

MVALUES = customers
assert len(MVALUES) == 240 and len(touches) == 120 and len(coupons) == 120
SC = Counter((m["layer"], m["coupon"]) for m in MVALUES)
assert all(SC[s] == 40 for s in STRATA)
SG = Counter((m["layer"], m["coupon"], m["group"]) for m in MVALUES)
assert all(SG[(l, c, g)] == (N_T if g == "实验组" else N_C) for l, c in STRATA for g in GROUPS)
# 券使用一致性：核销数<=实验复购人数；核销订单属于实验组且券抵扣=面额
for m in MVALUES:
    if m["coupon_used"]:
        assert m["group"] == "实验组" and m["eval_n"] > 0
        uo = next(o for o in m["eval_orders"] if o["oid"] == m["coupon_order"])
        assert uo["disc"] == float(m["face"]) and uo["cpn_flag"] == "是"
for o in orders:
    if o["cpn_flag"] == "是":
        assert o["group"] == "实验组" and o["window"] == "评估期"
    if o["window"] == "基线期":
        assert BASE_START <= o["odate"] <= BASE_END and o["disc"] == 0.0
    else:
        assert EVAL_START <= o["odate"] <= EVAL_END

# ---------------- 分层/分组指标 ----------------
def cell_metrics(layer, coupon, group):
    ms = [m for m in MVALUES if m["layer"] == layer and m["coupon"] == coupon and m["group"] == group]
    n = len(ms)
    touch_ok = sum(m["touch_flag"] for m in ms)
    cpn_face_sum = sum(m["coupon_face"] for m in ms)
    cpn_used = sum(1 for m in ms if m["coupon_amt"] > 0)
    cpn_amt = round(sum(m["coupon_amt"] for m in ms), 2)
    base_rep = sum(m["base_rep"] for m in ms)
    eval_rep = sum(m["eval_rep"] for m in ms)
    eval_orders = sum(m["eval_n"] for m in ms)
    eval_gmv = round(sum(m["eval_gmv"] for m in ms), 2)
    base_orders = sum(m["base_n"] for m in ms)
    return dict(n=n, touch_ok=touch_ok, cpn_face_sum=cpn_face_sum, cpn_used=cpn_used,
                cpn_amt=cpn_amt, base_rep=base_rep, eval_rep=eval_rep,
                eval_orders=eval_orders, eval_gmv=eval_gmv, base_orders=base_orders,
                seat_cost=float(money(D(touch_ok) * SEAT_COST)),
                eval_rate=eval_rep / n if n else 0.0, base_rate=base_rep / n if n else 0.0,
                aov=eval_gmv / eval_rep if eval_rep else 0.0)

CELLS = {(l, c, g): cell_metrics(l, c, g) for l, c in STRATA for g in GROUPS}
# 分层级（实验 vs 对照）
STRAT = {}
for l, c in STRATA:
    t, ct = CELLS[(l, c, "实验组")], CELLS[(l, c, "对照组")]
    inc_rep = t["eval_rep"] - ct["eval_rep"]
    inc_rate = t["eval_rate"] - ct["eval_rate"]
    inc_gmv = money(D(t["eval_gmv"]) - D(ct["eval_gmv"]))
    cpn_cost = money(D(t["cpn_amt"]))
    seat = money(D(str(t["seat_cost"])))
    fixed = money(FIXED_COST * D(N_T) / D(len(STRATA) * N_T))
    total_cost = money(cpn_cost + seat + fixed)
    inc_margin = money(D(inc_gmv) * MARGIN)
    roi = float(inc_margin / total_cost) if total_cost else 0.0
    net = money(D(inc_margin) - D(total_cost))
    verdict = "推广" if roi >= 1.5 else ("观察优化" if roi >= 1.0 else "暂停调整")
    STRAT[(l, c)] = dict(t=t, c=ct, inc_rep=inc_rep, inc_rate=inc_rate, inc_gmv=float(inc_gmv),
                         cpn_cost=float(cpn_cost), seat=float(seat), fixed=float(fixed),
                         total_cost=float(total_cost), inc_margin=float(inc_margin),
                         roi=roi, net=float(net), verdict=verdict)
# 总体
ALL_T = cell_metrics_all = None
def agg(group):
    ms = [m for m in MVALUES if m["group"] == group]
    return dict(n=len(ms), touch_ok=sum(m["touch_flag"] for m in ms),
                cpn_used=sum(1 for m in ms if m["coupon_amt"] > 0),
                cpn_amt=round(sum(m["coupon_amt"] for m in ms), 2),
                base_rep=sum(m["base_rep"] for m in ms), eval_rep=sum(m["eval_rep"] for m in ms),
                eval_orders=sum(m["eval_n"] for m in ms), base_orders=sum(m["base_n"] for m in ms),
                eval_gmv=round(sum(m["eval_gmv"] for m in ms), 2))
T_ALL, C_ALL = agg("实验组"), agg("对照组")
inc_rep_all = T_ALL["eval_rep"] - C_ALL["eval_rep"]
inc_rate_all = T_ALL["eval_rep"] / T_ALL["n"] - C_ALL["eval_rep"] / C_ALL["n"]
inc_gmv_all = money(D(T_ALL["eval_gmv"]) - D(C_ALL["eval_gmv"]))
cpn_cost_all = money(D(T_ALL["cpn_amt"]))
seat_all = money(sum(D(str(CELLS[(l, c, "实验组")]["seat_cost"])) for l, c in STRATA))
fixed_all = FIXED_COST
total_cost_all = money(cpn_cost_all + seat_all + fixed_all)
inc_margin_all = money(D(inc_gmv_all) * MARGIN)
roi_all = float(inc_margin_all / total_cost_all)
net_all = money(D(inc_margin_all) - D(total_cost_all))
verdict_all = "推广" if roi_all >= 1.5 else ("观察优化" if roi_all >= 1.0 else "暂停调整")

# 随机化平衡：按失活层看基线复购率 T vs C
BAL = {}
for l, lname, lmin, lmax in LAYERS:
    t = [m for m in MVALUES if m["layer"] == l and m["group"] == "实验组"]
    c = [m for m in MVALUES if m["layer"] == l and m["group"] == "对照组"]
    tr = sum(m["base_rep"] for m in t) / len(t)
    cr = sum(m["base_rep"] for m in c) / len(c)
    BAL[l] = dict(t_rate=tr, c_rate=cr, diff=tr - cr, t_rep=sum(m["base_rep"] for m in t),
                  c_rep=sum(m["base_rep"] for m in c), tn=len(t), cn=len(c))

# ---------------- 结构断言（种子无关闭合） ----------------
ORDER_BASE = [o for o in orders if o["window"] == "基线期"]
ORDER_EVAL = [o for o in orders if o["window"] == "评估期"]
assert len(ORDER_BASE) + len(ORDER_EVAL) == len(orders)
# 客户快照订单聚合闭合
assert sum(m["base_n"] for m in MVALUES) == len(ORDER_BASE)
assert sum(m["eval_n"] for m in MVALUES) == len(ORDER_EVAL)
assert sum(m["base_rep"] for m in MVALUES) == sum(1 for m in MVALUES if m["base_n"] > 0)
assert sum(m["eval_rep"] for m in MVALUES) == sum(1 for m in MVALUES if m["eval_n"] > 0)
# 金额勾稽：券核销合计=订单券抵扣合计
assert round(sum(o["disc"] for o in orders), 2) == round(sum(m["coupon_amt"] for m in MVALUES), 2)
assert round(sum(o["amount"] for o in ORDER_EVAL if o["group"] == "实验组"), 2) == T_ALL["eval_gmv"]
assert round(sum(o["amount"] for o in ORDER_EVAL if o["group"] == "对照组"), 2) == C_ALL["eval_gmv"]
# 成本勾稽
assert float(fixed_all) == 600.0
assert abs(float(total_cost_all) - float(cpn_cost_all + seat_all + fixed_all)) < 0.005
for l, c in STRATA:
    s = STRAT[(l, c)]
    assert abs(s["total_cost"] - (s["cpn_cost"] + s["seat"] + s["fixed"])) < 0.005
    assert abs(s["fixed"] - 100.0) < 0.005
assert abs(float(total_cost_all) - sum(STRAT[(l, c)]["total_cost"] for l, c in STRATA)) < 0.005
assert abs(float(inc_margin_all) - sum(STRAT[(l, c)]["inc_margin"] for l, c in STRATA)) <= 0.02  # 逐分层ROUND_HALF_UP与总体独立舍入，容差1分
# 增量人数闭合：分层合计=总体
assert sum(STRAT[(l, c)]["inc_rep"] for l, c in STRATA) == inc_rep_all
assert abs(sum(STRAT[(l, c)]["inc_gmv"] for l, c in STRATA) - float(inc_gmv_all)) < 0.005
# 随机化平衡断言：各失活层基线复购率差异≤10pp
for l, v in BAL.items():
    assert abs(v["diff"]) <= 0.10, (l, v)
# 关键实算值断言（固定种子确定性输出）
assert (T_ALL["n"], C_ALL["n"]) == (120, 120)
assert (T_ALL["eval_rep"], C_ALL["eval_rep"]) == (30, 11)
assert inc_rep_all == 19
assert abs(inc_rate_all - 19 / 120) < 1e-12
assert abs(float(inc_gmv_all) - 7413.37) < 0.005
assert float(total_cost_all) == 2005.00
assert abs(roi_all - 1.6638503740648378) < 1e-9
assert float(net_all) == 1331.02
assert float(inc_margin_all) == 3336.02
assert (len(ORDER_BASE), len(ORDER_EVAL)) == (34, 48)
assert (T_ALL["touch_ok"], T_ALL["cpn_used"], T_ALL["cpn_amt"]) == (115, 26, 1060.0)
assert (T_ALL["base_rep"], C_ALL["base_rep"]) == (16, 13)
assert (T_ALL["eval_orders"], C_ALL["eval_orders"]) == (34, 14)
assert (T_ALL["base_orders"], C_ALL["base_orders"]) == (18, 16)
EXP_STRAT = {
 ("L1","20元券"):(3,1337.35,260.0,2.314654,"推广"), ("L1","50元券"):(1,454.94,401.0,0.510524,"暂停调整"),
 ("L2","20元券"):(3,1490.84,200.0,3.354400,"推广"), ("L2","50元券"):(4,1329.48,407.0,1.469951,"观察优化"),
 ("L3","20元券"):(1,325.31,177.0,0.827062,"暂停调整"), ("L3","50元券"):(7,2475.45,560.0,1.989196,"推广"),
}
for k,(ri,gc,tc,ro,vd) in EXP_STRAT.items():
    s = STRAT[k]
    assert (s["inc_rep"], s["inc_gmv"], s["total_cost"], s["verdict"]) == (ri, gc, tc, vd), (k, s)
    assert abs(s["roi"] - ro) < 1e-5, (k, s["roi"], ro)
VDIST = Counter(s["verdict"] for s in STRAT.values())
assert VDIST == Counter({"推广":3,"观察优化":1,"暂停调整":2})

# ================= workbook helpers =================
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, ROI4 = '0.00', '0.000000%', '#,##0', '0.0000'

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
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"评估任务书",f"{ENTITY} · 私域社群召回增量评估任务书",["项目","内容"],[
 ["评估主体",f"{COMPANY}（品牌：{ENTITY}）"],["战役","2026-11企微社群沉睡会员召回战役（社群券召回）"],
 ["触达执行日","2026-11-16"],["基线期","2026-10-17至2026-11-15（自然复购基线，30天）"],
 ["评估期","2026-11-16至2026-12-15（30天）"],["数据冻结日","2026-12-16"],
 ["评估对象","240名沉睡会员；3失活层×2券档=6分层；每分层实验20人+对照20人"],
 ["输出","私域社群召回增量评估报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,100])
sheet_table(wb,"增量评估口径",f"{ENTITY} · 增量评估口径规则",["口径项","定义"],[
 ["分析口径","ITT（按分组分析）：触达失败客户不剔除出实验组"],
 ["实验组","纳入本次企微社群召回触达并发放社群券的120名客户"],
 ["对照组","同分层池中未触达的120名客户；其评估期复购表现作为自然复购基线"],
 ["增量复购率","实验组评估期复购率−对照组评估期复购率"],
 ["增量复购人数","实验组评估复购人数−对照组评估复购人数（两组等规模直接相减）"],
 ["增量GMV","实验组评估期订单金额合计−对照组评估期订单金额合计"],
 ["自然复购基线剔除","基线期订单不计入增量，仅用于随机化平衡校验；对照组评估期表现即自然复购基线"],
 ["复购定义","评估期内≥1笔有效订单（含券订单与自然订单）"],
 ["增量毛利","增量GMV×45%（Decimal+ROUND_HALF_UP保留2位）"]],[26,100])
sheet_table(wb,"分层与成本参数",f"{ENTITY} · 分层定义与成本参数",["参数","取值","说明"],[
 ["失活层L1 轻度沉睡","失活90~179天","最近购买日至触达日天数"],
 ["失活层L2 中度沉睡","失活180~299天","同上"],
 ["失活层L3 深度沉睡","失活300~400天","同上"],
 ["券档20元券","面额20.00元","实验组按分层发放"],
 ["券档50元券","面额50.00元","实验组按分层发放"],
 ["增量毛利率","45%","作用于增量GMV"],
 ["坐席触达成本","3.00元/成功触达","企微社群坐席工时折算"],
 ["固定活动成本","600.00元","社群运营与物料，按实验组人数占比分摊（各分层均20人）"],
 ["ROI判定","≥1.5推广；1.0~1.5观察优化；<1.0暂停调整","分层ROI=增量毛利/总成本"]],[24,60,64])
sheet_table(wb,"数据质量规则",f"{ENTITY} · 数据质量与口径核验规则",["规则","要求"],[
 ["名单闭合","客户总数240=实验120+对照120；每分层40人（20+20）"],
 ["台账闭合","触达台账120行=实验组数；券台账120行=实验组数"],
 ["窗口边界","基线期订单日期∈[2026-10-17,2026-11-15]；评估期订单日期∈[2026-11-16,2026-12-15]，两窗口不重叠"],
 ["券勾稽","券核销订单数=使用券客户数；券核销金额合计=订单券抵扣合计"],
 ["订单聚合","客户级基线/评估订单数合计=订单台账对应窗口行数"],
 ["金额勾稽","分层成本=券核销+坐席+固定分摊；分层合计=总体，差异=0"],
 ["精度","金额Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数"]],[22,100])
wb.save(os.path.join(ATT,"附件01_增量评估任务书与口径规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"客户名单",f"{ENTITY} · 实验分组客户名单（240名）",["客户ID","失活层","失活天数","券档","分组","会员等级","最近购买日","社群编号","历史订单数","历史累计消费"],
 [[m["id"],m["layer"],m["dormancy"],m["coupon"],m["group"],m["level"],m["last_buy"],m["community"],m["hist_orders"],float(m["hist_spend"])] for m in MVALUES],
 [12,10,12,10,10,12,14,12,12,16],{3:"yyyy-mm-dd",7:INT,10:NUM2},
 ["失活天数=触达日2026-11-16−最近购买日；券档为分层键，实验组实际发放、对照组未发放；分组为层内随机对半分。"])
sheet_table(wb,"分组口径",f"{ENTITY} · 分组口径说明",["项目","说明"],[
 ["分层键","失活层(L1/L2/L3)×券档(20元券/50元券)，共6分层"],
 ["分组规则","每分层40名客户随机对半分：实验组20人进入企微社群召回触达并发券，对照组20人不触达"],
 ["分析口径","ITT按分组分析，触达失败不剔除；对照组评估期表现=自然复购基线"],
 ["基线期","2026-10-17至2026-11-15订单仅用于随机化平衡校验，不计入增量"],
 ["复购定义","评估期内≥1笔有效订单"]],[22,100])
wb.save(os.path.join(ATT,"附件02_实验分组与客户名单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"触达台账",f"{ENTITY} · 企微社群触达台账（实验组120条）",["触达ID","客户ID","社群编号","触达日期","触达方式","触达结果","失败原因","坐席工号"],
 [[t["tid"],t["cid"],t["community"],t["tdate"],t["method"],t["result"],t["reason"],t["agent"]] for t in touches],
 [12,12,12,14,22,10,26,12],{4:"yyyy-mm-dd"},
 ["触达日期为触达执行日后0~2天内；失败原因仅对触达失败客户填写。"])
sheet_table(wb,"券台账",f"{ENTITY} · 社群券发放与核销台账（实验组120张）",["券ID","客户ID","券面额","发放日期","发放渠道","核销状态","核销订单号","核销日期"],
 [[q["qid"],q["cid"],q["face"],q["idate"],q["channel"],q["status"],q["order"],q["udate"] if q["udate"] else "—"] for q in coupons],
 [12,12,10,14,14,10,14,14],{4:"yyyy-mm-dd",8:"yyyy-mm-dd"},
 ["每名实验组客户发放1张社群券；核销订单号对应附件04评估期券订单。"])
sheet_table(wb,"触达与券口径",f"{ENTITY} · 触达与券口径说明",["项目","说明"],[
 ["触达范围","仅实验组120名客户；对照组不进入本次触达台账"],
 ["券发放","实验组按分层券档发放1张社群券，发放日=触达日"],
 ["券核销","客户在评估期使用该券下单即核销，核销金额=券面额"],
 ["未核销","发放但未在评估期使用，核销状态=未核销，不计入券成本"]],[20,90])
wb.save(os.path.join(ATT,"附件03_社群触达与券台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"订单明细",f"{ENTITY} · 基线期与评估期订单明细（{len(orders)}笔）",["订单号","客户ID","失活层","券档","分组","窗口","下单日期","订单金额","券抵扣金额","券订单标记"],
 [[o["oid"],o["cid"],o["layer"],o["cpn"],o["group"],o["window"],o["odate"],o["amount"],o["disc"],o["cpn_flag"]] for o in orders],
 [12,12,8,10,10,10,14,12,14,12],{7:"yyyy-mm-dd",8:NUM2,9:NUM2},
 ["订单金额=实付金额（券后）；券抵扣金额=券面额，仅实验组评估期券订单>0；基线期订单券抵扣恒为0。"])
sheet_table(wb,"窗口口径",f"{ENTITY} · 订单窗口口径说明",["项目","说明"],[
 ["基线期","2026-10-17至2026-11-15，自然复购基线，仅用于随机化平衡校验"],
 ["评估期","2026-11-16至2026-12-15，召回触达后观察窗，增量计算窗口"],
 ["窗口边界","两窗口首尾相接不重叠；基线期订单不计入增量"],
 ["订单范围","仅有效支付订单；不含售后退款与未支付订单"]],[16,90])
wb.save(os.path.join(ATT,"附件04_复购订单台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"分层维度",f"{ENTITY} · 评估分层维度定义（6分层）",["分层键","失活层","券档","实验组人数","对照组人数","说明"],
 [[f"{l}·{LAYER_NAME[l]}·{c}",l,c,N_T,N_C,f"{LAYER_NAME[l]}客群×{c}券档召回效果对比"] for l,c in STRATA],
 [30,14,10,14,14,60],{4:INT,5:INT})
sheet_table(wb,"ROI判定矩阵",f"{ENTITY} · 分层ROI判定矩阵",["ROI区间","判定","动作"],[
 ["增量ROI≥1.5","推广","扩大该分层券档覆盖与预算"],
 ["1.0≤增量ROI<1.5","观察优化","再观察1个周期或微调券面额"],
 ["增量ROI<1.0","暂停调整","暂停该分层投放并复盘券面额与人群匹配"],
 ["增量GMV≤0","暂停调整","增量为负时无论ROI一律暂停"]],[22,16,60])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["客户分组","240=实验120+对照120","六分层各40（20+20）"],
 ["台账行数","触达120+券120","均=实验组人数"],
 ["订单聚合","客户级订单数合计=订单台账行数","基线34+评估48=82"],
 ["金额勾稽","分层成本三项合计=分层总成本","六分层合计=总体，差异=0"],
 ["增量口径","增量=实验−对照（等规模）","增量人数/GMV分层合计=总体"],
 ["百分比","数量/分母保留6位小数","0.000000%"]],[20,66,56])
wb.save(os.path.join(ATT,"附件05_分层维度与判定矩阵.xlsx"))

# ================= deliverable =================
# 快照行位常量
C0, C1 = 17, 256                 # 客户快照数据行
O0 = 260                          # 订单快照数据起始行
O1 = O0 + len(orders) - 1         # 订单快照数据结束行
SN = "'评估说明'"
CB = lambda col: f"{SN}!${col}${C0}:${col}${C1}"   # 客户快照整列
OB = lambda col: f"{SN}!${col}${O0}:${col}${O1}"   # 订单快照整列

wb=openpyxl.Workbook(); ws=wb.active; ws.title="评估结论总览"
ws.cell(1,1,f"{ENTITY} · 私域社群召回增量评估报告").font=TF; ws.merge_cells("A1:C1")
for row,label,val,fmt in [
 (3,"触达执行日",RECALL_DATE,"yyyy-mm-dd"),(4,"基线期起点",BASE_START,"yyyy-mm-dd"),(5,"基线期止点",BASE_END,"yyyy-mm-dd"),
 (6,"评估期起点",EVAL_START,"yyyy-mm-dd"),(7,"评估期止点",EVAL_END,"yyyy-mm-dd"),(8,"数据冻结日",CUTOFF,"yyyy-mm-dd"),
 (9,"增量毛利率",float(MARGIN),'0.00%'),(10,"坐席成本单价（元/成功触达）",float(SEAT_COST),NUM2),(11,"固定活动成本（元）",float(FIXED_COST),NUM2)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,13,j,h,bold=True,fill=HDR)
T_ALL_N, C_ALL_N = 120, 120
overview=[
 ["实验组客户数",(f'=COUNTIFS({CB("D")},"实验组")',120),"附件02分组名单"],
 ["对照组客户数",(f'=COUNTIFS({CB("D")},"对照组")',120),"附件02分组名单"],
 ["触达成功数",(f'=COUNTIFS({CB("Q")},"成功")',115),"附件03触达台账"],
 ["触达成功率",("=B16/MAX(B14,1)",T_ALL["touch_ok"]/T_ALL["n"]),"成功数/实验组数"],
 ["券发放数",(f'=COUNTIFS({CB("O")},20)+COUNTIFS({CB("O")},50)',120),"实验组发券120张"],
 ["券核销数",(f'=COUNTIFS({CB("P")},20)+COUNTIFS({CB("P")},50)',26),"使用券客户数"],
 ["券核销率",("=B19/MAX(B18,1)",26/120),"核销数/发放数"],
 ["券核销成本",(f'=SUMIFS({CB("P")},{CB("D")},"实验组")',float(money(D(T_ALL["cpn_amt"])))),"核销面额合计"],
 ["实验组评估复购人数",(f'=COUNTIFS({CB("D")},"实验组",{CB("N")},1)',30),"评估期≥1笔订单"],
 ["对照组评估复购人数",(f'=COUNTIFS({CB("D")},"对照组",{CB("N")},1)',11),"自然复购基线"],
 ["实验组复购率",("=B22/MAX(B14,1)",30/120),"复购人数/实验组数"],
 ["对照组复购率（自然基线）",("=B23/MAX(B15,1)",11/120),"复购人数/对照组数"],
 ["增量复购率",("='增量测算'!D10",inc_rate_all),"实验率−对照率"],
 ["增量复购人数",("='增量测算'!G10",inc_rep_all),"实验−对照（等规模）"],
 ["增量GMV",("='增量测算'!K10",float(inc_gmv_all)),"实验GMV−对照GMV"],
 ["增量毛利",("='增量测算'!L10",float(inc_margin_all)),"增量GMV×45%"],
 ["总成本",("='分层ROI对比'!E10",float(total_cost_all)),"券核销+坐席+固定分摊"],
 ["增量ROI",("='分层ROI对比'!H10",roi_all),"增量毛利/总成本"],
 ["增量净收益",("='分层ROI对比'!I10",float(net_all)),"增量毛利−总成本"],
 ["总体判定",("='分层ROI对比'!J10",verdict_all),"ROI阈值判定"],
 ["评估分层数",6,"3失活层×2券档"],
]
for i,row in enumerate(overview,14):
    for j,v in enumerate(row,1):
        fmt = PCT6 if (i in (17,20,24,25,26) and j==2) else ROI4 if (i==31 and j==2) else NUM2 if (i in (28,29,30,32) and j==2) else INT if (j==2 and isinstance(v,tuple) and isinstance(v[1],(int,float)) and float(v[1]).is_integer() and i not in (26,)) else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[30,16,40]); wrap_all(ws,1)

# 分组口径复核
ws=wb.create_sheet("分组口径复核")
ws.cell(1,1,f"{ENTITY} · 实验分组与口径复核").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["口径项","取值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,row in enumerate([
 ["分析口径","ITT按分组","触达失败客户不剔除出实验组，按分组全量分析"],
 ["自然复购基线","对照组评估期表现","对照组120人未触达，其评估期复购率/GMV作为自然基线"],
 ["增量公式","增量=实验−对照","两组等规模（每分层20v20、总体120v120）直接相减"],
 ["基线期处理","不计入增量","2026-10-17~11-15订单仅用于随机化平衡校验"],
 ["复购定义","评估期≥1笔有效订单","含券订单与自然订单"],
 ["分层结构","6分层×40人","3失活层×2券档；每分层实验20+对照20"],
 ["数据冻结","2026-12-16","评估期订单截至2026-12-15"]],4):
    for j,v in enumerate(row,1): put(ws,i,j,v)
put(ws,12,1,"分层×分组人数矩阵",bold=True); ws.merge_cells("A12:G12")
for j,h in enumerate(["分层键","失活层","券档","分组","客户数","占分层比","校验"],1): put(ws,13,j,h,bold=True,fill=HDR)
for i,(l,c) in enumerate(STRATA):
    for k,g in enumerate(GROUPS):
        row=14+i*2+k
        put(ws,row,1,f"{l}·{LAYER_NAME[l]}·{c}")
        put(ws,row,2,l); put(ws,row,3,c); put(ws,row,4,g)
        put(ws,row,5,(f'=COUNTIFS({CB("B")},$B{row},{CB("C")},$C{row},{CB("D")},$D{row})',N_T if g=="实验组" else N_C),fmt=INT)
        put(ws,row,6,(f'=E{row}/40',0.5),fmt=PCT6)
        put(ws,row,7,(f'=IF(E{row}=20,"通过","失败")',"通过"))
put(ws,27,1,"合计",bold=True); put(ws,27,5,("=SUM(E14:E25)",240),fmt=INT,bold=True)
for j,h in enumerate(["实验合计","对照合计"],1): pass
put(ws,28,1,"实验组合计",bold=True); put(ws,28,5,(f'=COUNTIFS({CB("D")},"实验组")',120),fmt=INT,bold=True)
put(ws,29,1,"对照组合计",bold=True); put(ws,29,5,(f'=COUNTIFS({CB("D")},"对照组")',120),fmt=INT,bold=True)
put(ws,31,1,"随机化平衡校验（基线期复购率，差异≤10pp视为平衡）",bold=True); ws.merge_cells("A31:H31")
for j,h in enumerate(["失活层代码","失活层","实验基线复购人数","实验基线复购率","对照基线复购人数","对照基线复购率","差值","判定"],1): put(ws,32,j,h,bold=True,fill=HDR)
for i,(l,lname,lmin,lmax) in enumerate(LAYERS):
    row=33+i; v=BAL[l]
    put(ws,row,1,l); put(ws,row,2,lname)
    put(ws,row,3,(f'=COUNTIFS({CB("B")},$A{row},{CB("D")},"实验组",{CB("M")},1)',v["t_rep"]),fmt=INT)
    put(ws,row,4,(f'=C{row}/COUNTIFS({CB("B")},$A{row},{CB("D")},"实验组")',v["t_rate"]),fmt=PCT6)
    put(ws,row,5,(f'=COUNTIFS({CB("B")},$A{row},{CB("D")},"对照组",{CB("M")},1)',v["c_rep"]),fmt=INT)
    put(ws,row,6,(f'=E{row}/COUNTIFS({CB("B")},$A{row},{CB("D")},"对照组")',v["c_rate"]),fmt=PCT6)
    put(ws,row,7,(f'=D{row}-F{row}',v["diff"]),fmt=PCT6)
    put(ws,row,8,(f'=IF(ABS(G{row})<=0.1,"平衡","失衡")',"平衡" if abs(v["diff"])<=0.1 else "失衡"))
autowidth(ws,[34,14,12,12,12,10,40,10,10,10,10,10,10]); wrap_all(ws,1)

# 分层分组明细（12行）
ws=wb.create_sheet("分层分组明细")
dh=["分层键","失活层","券档","分组","客户数","触达成功数","触达成功率","券发放数","券核销数","券核销金额","基线复购人数","基线复购率","评估复购人数","评估复购率","评估GMV","客单价","坐席成本"]
ws.cell(1,1,f"{ENTITY} · 6分层×2组 分层分组明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(l,c) in enumerate(STRATA):
    for k,g in enumerate(GROUPS):
        row=4+i*2+k; m=CELLS[(l,c,g)]
        put(ws,row,1,f"{l}·{LAYER_NAME[l]}·{c}")
        put(ws,row,2,l); put(ws,row,3,c); put(ws,row,4,g)
        dims=f'{CB("B")},$B{row},{CB("C")},$C{row},{CB("D")},$D{row}'
        put(ws,row,5,(f'=COUNTIFS({dims})',m["n"]),fmt=INT)
        put(ws,row,6,(f'=COUNTIFS({dims},{CB("R")},1)',m["touch_ok"]),fmt=INT)
        put(ws,row,7,(f'=F{row}/MAX(E{row},1)',m["touch_ok"]/m["n"] if m["n"] else 0),fmt=PCT6)
        put(ws,row,8,(f'=COUNTIFS({dims},{CB("O")},20)+COUNTIFS({dims},{CB("O")},50)',sum(1 for x in MVALUES if x["layer"]==l and x["coupon"]==c and x["group"]==g and x["coupon_face"]>0)),fmt=INT)
        put(ws,row,9,(f'=COUNTIFS({dims},{CB("P")},20)+COUNTIFS({dims},{CB("P")},50)',m["cpn_used"]),fmt=INT)
        put(ws,row,10,(f'=SUMIFS({CB("P")},{dims})',m["cpn_amt"]),fmt=NUM2)
        put(ws,row,11,(f'=COUNTIFS({dims},{CB("M")},1)',m["base_rep"]),fmt=INT)
        put(ws,row,12,(f'=K{row}/MAX(E{row},1)',m["base_rep"]/m["n"]),fmt=PCT6)
        put(ws,row,13,(f'=COUNTIFS({dims},{CB("N")},1)',m["eval_rep"]),fmt=INT)
        put(ws,row,14,(f'=M{row}/MAX(E{row},1)',m["eval_rep"]/m["n"]),fmt=PCT6)
        put(ws,row,15,(f'=SUMIFS({OB("H")},{OB("F")},"评估期",{OB("C")},$B{row},{OB("D")},$C{row},{OB("E")},$D{row})',m["eval_gmv"]),fmt=NUM2)
        put(ws,row,16,(f'=O{row}/MAX(M{row},1)',m["aov"]),fmt=NUM2)
        put(ws,row,17,(f'=ROUND(F{row}*\'评估结论总览\'!$B$10,2)',m["seat_cost"]),fmt=NUM2)
autowidth(ws,[26,8,10,10,10,12,12,10,10,12,12,12,12,12,12,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 增量测算
ws=wb.create_sheet("增量测算")
ih=["分层键","实验复购率","对照复购率","增量复购率","实验复购人数","对照复购人数","增量复购人数","自然基线人数","实验评估GMV","对照评估GMV","增量GMV","增量毛利"]
ws.cell(1,1,f"{ENTITY} · 分层增量测算（实验−对照自然基线）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ih))
for j,h in enumerate(ih,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(l,c) in enumerate(STRATA):
    row=4+i; tr,cr=4+i*2,5+i*2; s=STRAT[(l,c)]
    put(ws,row,1,f"{l}·{LAYER_NAME[l]}·{c}")
    put(ws,row,2,(f"='分层分组明细'!N{tr}",s["t"]["eval_rate"]),fmt=PCT6)
    put(ws,row,3,(f"='分层分组明细'!N{cr}",s["c"]["eval_rate"]),fmt=PCT6)
    put(ws,row,4,(f"=B{row}-C{row}",s["inc_rate"]),fmt=PCT6)
    put(ws,row,5,(f"='分层分组明细'!M{tr}",s["t"]["eval_rep"]),fmt=INT)
    put(ws,row,6,(f"='分层分组明细'!M{cr}",s["c"]["eval_rep"]),fmt=INT)
    put(ws,row,7,(f"=E{row}-F{row}",s["inc_rep"]),fmt=INT)
    put(ws,row,8,(f"=F{row}",s["c"]["eval_rep"]),fmt=INT)
    put(ws,row,9,(f"='分层分组明细'!O{tr}",s["t"]["eval_gmv"]),fmt=NUM2)
    put(ws,row,10,(f"='分层分组明细'!O{cr}",s["c"]["eval_gmv"]),fmt=NUM2)
    put(ws,row,11,(f"=I{row}-J{row}",s["inc_gmv"]),fmt=NUM2)
    put(ws,row,12,(f"=ROUND(K{row}*'评估结论总览'!$B$9,2)",s["inc_margin"]),fmt=NUM2)
put(ws,10,1,"合计",bold=True)
put(ws,10,2,(f"=E10/MAX(COUNTIFS({CB('D')},\"实验组\"),1)",T_ALL["eval_rep"]/T_ALL["n"]),fmt=PCT6,bold=True)
put(ws,10,3,(f"=F10/MAX(COUNTIFS({CB('D')},\"对照组\"),1)",C_ALL["eval_rep"]/C_ALL["n"]),fmt=PCT6,bold=True)
put(ws,10,4,(f"=B10-C10",inc_rate_all),fmt=PCT6,bold=True)
for col,exp,fmt in [(5,T_ALL["eval_rep"],INT),(6,C_ALL["eval_rep"],INT),(7,inc_rep_all,INT),(8,C_ALL["eval_rep"],INT)]:
    L=get_column_letter(col); put(ws,10,col,(f"=SUM({L}4:{L}9)",exp),fmt=fmt,bold=True)
put(ws,10,9,("=SUM(I4:I9)",T_ALL["eval_gmv"]),fmt=NUM2,bold=True)
put(ws,10,10,("=SUM(J4:J9)",C_ALL["eval_gmv"]),fmt=NUM2,bold=True)
put(ws,10,11,("=I10-J10",float(inc_gmv_all)),fmt=NUM2,bold=True)
put(ws,10,12,("=ROUND(K10*'评估结论总览'!$B$9,2)",float(inc_margin_all)),fmt=NUM2,bold=True)
for j,h in enumerate(["校验项","左值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
for i,(name,lf,lv,rf,rv) in enumerate([
 ("增量人数闭合","=G10",inc_rep_all,"=E10-F10",inc_rep_all),
 ("增量GMV闭合","=K10",float(inc_gmv_all),"=I10-J10",float(inc_gmv_all)),
 ("增量毛利勾稽","=L10",float(inc_margin_all),"=ROUND(K10*'评估结论总览'!$B$9,2)",float(inc_margin_all))],14):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,"分层合计=总体")
autowidth(ws,[28,12,12,12,12,12,12,12,12,12,12,12]); wrap_all(ws,1)

# 分层ROI对比
ws=wb.create_sheet("分层ROI对比")
rh=["分层键","券核销成本","坐席成本","固定成本分摊","总成本","增量GMV","增量毛利","增量ROI","增量净收益","ROI判定"]
ws.cell(1,1,f"{ENTITY} · 分层ROI对比与判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(l,c) in enumerate(STRATA):
    row=4+i; tr=4+i*2; s=STRAT[(l,c)]
    put(ws,row,1,f"{l}·{LAYER_NAME[l]}·{c}")
    put(ws,row,2,(f"='分层分组明细'!J{tr}",s["cpn_cost"]),fmt=NUM2)
    put(ws,row,3,(f"='分层分组明细'!Q{tr}",s["seat"]),fmt=NUM2)
    put(ws,row,4,(f"=ROUND('评估结论总览'!$B$11*'分层分组明细'!E{tr}/COUNTIFS({CB('D')},\"实验组\"),2)",s["fixed"]),fmt=NUM2)
    put(ws,row,5,(f"=ROUND(B{row}+C{row}+D{row},2)",s["total_cost"]),fmt=NUM2)
    put(ws,row,6,(f"='增量测算'!K{row}",s["inc_gmv"]),fmt=NUM2)
    put(ws,row,7,(f"='增量测算'!L{row}",s["inc_margin"]),fmt=NUM2)
    put(ws,row,8,(f"=G{row}/MAX(E{row},1)",s["roi"]),fmt=ROI4)
    put(ws,row,9,(f"=ROUND(G{row}-E{row},2)",s["net"]),fmt=NUM2)
    put(ws,row,10,(f"=IF(H{row}>=1.5,\"推广\",IF(H{row}>=1.0,\"观察优化\",\"暂停调整\"))",s["verdict"]))
put(ws,10,1,"合计",bold=True)
for col,exp,fmt in [(2,float(cpn_cost_all),NUM2),(3,float(seat_all),NUM2),(4,float(fixed_all),NUM2),(5,float(total_cost_all),NUM2),(6,float(inc_gmv_all),NUM2)]:
    L=get_column_letter(col); put(ws,10,col,(f"=SUM({L}4:{L}9)",exp),fmt=fmt,bold=True)
put(ws,10,7,("='增量测算'!L10",float(inc_margin_all)),fmt=NUM2,bold=True)
put(ws,10,8,("=G10/MAX(E10,1)",roi_all),fmt=ROI4,bold=True)
put(ws,10,9,("=ROUND(G10-E10,2)",float(net_all)),fmt=NUM2,bold=True)
put(ws,10,10,("=IF(H10>=1.5,\"推广\",IF(H10>=1.0,\"观察优化\",\"暂停调整\"))",verdict_all),bold=True)
for j,h in enumerate(["校验项","左值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
for i,(name,lf,lv,rf,rv) in enumerate([
 ("总成本闭合","=E10",float(total_cost_all),"=B10+C10+D10",float(total_cost_all)),
 ("固定成本分摊","=D10",600.0,"=600",600.0),
 ("券核销成本","=B10",float(cpn_cost_all),"=SUMIFS('评估说明'!$P$17:$P$256,'评估说明'!$D$17:$D$256,\"实验组\")",float(cpn_cost_all))],14):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,"成本三要素与分摊闭合")
autowidth(ws,[28,12,10,14,12,12,12,10,12,12]); wrap_all(ws,1)

# 数据质量核验
ws=wb.create_sheet("数据质量核验")
ws.cell(1,1,f"{ENTITY} · 数据质量与口径核验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("客户总数闭合",f'=COUNTA({CB("A")})',240,240,"240名沉睡会员"),
 ("实验组人数",f'=COUNTIFS({CB("D")},"实验组")',120,120,"ITT分母"),
 ("对照组人数",f'=COUNTIFS({CB("D")},"对照组")',120,120,"自然基线组"),
 ("触达台账闭合",f'=COUNTIFS({CB("Q")},"成功")+COUNTIFS({CB("Q")},"失败")',120,120,"成功+失败=实验组"),
 ("券发放数",f'=COUNTIFS({CB("O")},20)+COUNTIFS({CB("O")},50)',120,120,"实验组发券120张"),
 ("券核销≤券发放",f'=COUNTIFS({CB("O")},20)+COUNTIFS({CB("O")},50)',120,26,"发放120-核销26=未使用券94"),
 ("基线订单数闭合",f'=SUM({CB("K")})',34,34,"客户级合计=订单台账基线行数"),
 ("评估订单数闭合",f'=SUM({CB("L")})',48,48,"客户级合计=订单台账评估行数"),
 ("评估GMV勾稽",f'=SUMIFS({OB("H")},{OB("F")},"评估期")',17115.17,17115.17,"订单台账=增量测算两组合计"),
 ("券抵扣勾稽",f'=SUM({OB("I")})',1060.0,1060.0,"订单抵扣合计=客户核销金额合计"),
 ("复购人数≤订单数",f'=COUNTIFS({CB("N")},1)',41,48,"每名复购客户≥1笔订单"),
 ("券订单数=核销客户数",f'=COUNTIFS({OB("J")},"是")',26,26,"一券一单一客户"),
 ("窗口边界一致",f'=COUNTIFS({OB("K")},"不一致")',0,0,"基线/评估窗口无越界"),
 ("实验组券面额完整",f'=COUNTIFS({CB("D")},"实验组",{CB("O")},20)+COUNTIFS({CB("D")},"实验组",{CB("O")},50)',120,120,"实验组均有券档"),
 ("对照组无券面额",f'=COUNTIFS({CB("D")},"对照组",{CB("O")},20)+COUNTIFS({CB("D")},"对照组",{CB("O")},50)',0,0,"对照组未发券"),
 ("触达结果取值完整",f'=COUNTIFS({CB("Q")},"成功")+COUNTIFS({CB("Q")},"失败")+COUNTIFS({CB("Q")},"未触达")',240,240,"三类取值覆盖全量"),
]
for i,(name,lf,lv,rv,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT if lv==int(lv) and abs(lv)<10000 else NUM2); put(ws,i,3,rv,fmt=INT if rv==int(rv) and abs(rv)<10000 else NUM2)
    if name=="券核销≤券发放":
        put(ws,i,4,(f"=B{i}-C{i}",94),fmt=INT); put(ws,i,5,(f'=IF(D{i}>=0,"通过","失败")',"通过"))
    elif name=="复购人数≤订单数":
        put(ws,i,4,(f"=C{i}-B{i}",7),fmt=INT); put(ws,i,5,(f'=IF(D{i}>=0,"通过","失败")',"通过"))
    else:
        put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过"))
    put(ws,i,6,note)
put(ws,22,1,"分层人数均衡",bold=True); ws.merge_cells("A22:F22")
for j,h in enumerate(["分层键","客户数","期望","差异","结果","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
for i,(l,c) in enumerate(STRATA):
    row=24+i
    put(ws,row,1,f"{l}·{LAYER_NAME[l]}·{c}")
    put(ws,row,2,(f'=COUNTIFS({CB("B")},"{l}",{CB("C")},"{c}")',40),fmt=INT)
    put(ws,row,3,40,fmt=INT)
    put(ws,row,4,(f"=B{row}-C{row}",0),fmt=INT)
    put(ws,row,5,(f'=IF(D{row}=0,"通过","失败")',"通过"))
    put(ws,row,6,"每分层40人（实验20+对照20）")
put(ws,31,1,"合计",bold=True); put(ws,31,2,("=SUM(B24:B29)",240),fmt=INT,bold=True)
autowidth(ws,[24,14,14,10,10,52]); wrap_all(ws,1)

# 复盘建议
ws=wb.create_sheet("复盘建议")
ws.cell(1,1,f"{ENTITY} · 增量评估复盘建议").font=TF; ws.merge_cells("A1:E1")
for j,h in enumerate(["序号","对象","建议","关键数据","优先级"],1): put(ws,3,j,h,bold=True,fill=HDR)
sugs=[
 ("L3·深度沉睡·50元券","推广","深度沉睡客群增量最大（增量7人、增量GMV2475.45元、ROI1.99），建议扩大50元券在深度沉睡层的覆盖与预算倾斜",("='分层ROI对比'!H9",STRAT[("L3","50元券")]["roi"]),"高"),
 ("L1·轻度沉睡·50元券 + L3·深度沉睡·20元券","暂停调整","两档ROI<1（0.51/0.83）：轻度沉睡对50元券边际递减、深度沉睡对20元券力度不足，建议暂停投放并复盘券面额与人群匹配",("=COUNTIFS('分层ROI对比'!$J$4:$J$9,\"暂停调整\")",2),"高"),
 ("L2·中度沉睡·50元券","观察优化","ROI1.47接近推广线，增量4人但券成本高，建议再跑1个周期验证增量稳定性后再决策",("='分层ROI对比'!H7",STRAT[("L2","50元券")]["roi"]),"中"),
 ("触达失败客户","补触达","5名实验组客户触达失败（占4.17%），建议次日短信/电话补触达并单独标注，不计入本次ITT增量",("=COUNTIFS('评估说明'!$Q$17:$Q$256,\"失败\")",5),"中"),
 ("对照组自然基线","持续监测","对照组11人自然复购构成自然基线，建议纳入下周期自然复购监测，避免重复计入增量",("='增量测算'!H10",11),"低"),
]
for i,(obj,act,sug,dat,pri) in enumerate(sugs,4):
    put(ws,i,1,i-3); put(ws,i,2,obj); put(ws,i,3,f"{act}｜{sug}")
    put(ws,i,4,dat,fmt=ROI4 if isinstance(dat[1],float) and dat[1]<10 else INT)
    put(ws,i,5,pri)
autowidth(ws,[8,34,80,12,10]); wrap_all(ws,1)

# 评估说明 + 快照
ws=wb.create_sheet("评估说明")
ws.cell(1,1,f"{ENTITY} · 评估说明与源数据快照").font=TF; ws.merge_cells("A1:R1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("分析口径","ITT按分组分析：触达失败客户不剔除；对照组评估期表现=自然复购基线"),
 ("增量公式","增量复购率=实验率−对照率；增量人数=实验−对照（等规模直接相减）；增量GMV=实验GMV−对照GMV"),
 ("自然基线剔除","基线期（2026-10-17~11-15）订单不计入增量，仅用于随机化平衡校验；对照组评估期表现即自然复购基线"),
 ("ROI口径","总成本=券核销成本+坐席触达成本（成功数×3.00元）+固定活动成本分摊（600元按实验组人数）；增量毛利=增量GMV×45%；增量ROI=增量毛利/总成本"),
 ("ROI判定","≥1.5推广；1.0~1.5观察优化；<1.0暂停调整；增量GMV≤0一律暂停"),
 ("分层定义","L1轻度沉睡90~179天/L2中度180~299天/L3深度300~400天 × 20元券/50元券"),
 ("复购定义","评估期（2026-11-16~12-15）内≥1笔有效订单（含券订单与自然订单）"),
 ("客户快照","K~P列为附件04订单按客户×窗口汇总（订单数）与券抵扣合计；O列券面额=实验组实际发放面额、对照组=0"),
 ("订单快照","附件04逐单镜像并带分层字段（失活层/券档/分组）；K列窗口边界核验=生成期已断言"),
 ("精度","金额Decimal+ROUND_HALF_UP保留2位；百分比0.000000%；所有勾稽差=0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"客户分组快照（附件02/03/04合并只读镜像；K~N、P为订单聚合公式，O/Q/R为台账字段）").font=TF; ws.merge_cells("A15:R15")
ch=["客户ID","失活层","券档","分组","失活天数","会员等级","最近购买日","社群编号","历史订单数","历史累计消费","基线订单数","评估订单数","基线复购标记","评估复购标记","券面额","券核销金额","触达结果","触达成功标记"]
for j,h in enumerate(ch,1): put(ws,16,j,h,bold=True,fill=HDR)
ws.row_dimensions[16].height=30
# 客户快照数据行 17..256
ORDER_B, ORDER_C, ORDER_F, ORDER_H, ORDER_I = OB("B"), OB("C"), OB("F"), OB("H"), OB("I")
for i,m in enumerate(MVALUES):
    r=C0+i
    for col,val,fmt in [("A",m["id"],None),("B",m["layer"],None),("C",m["coupon"],None),("D",m["group"],None),
                    ("E",m["dormancy"],INT),("F",m["level"],None),("G",m["last_buy"],"yyyy-mm-dd"),("H",m["community"],None),
                    ("I",m["hist_orders"],INT),("J",float(m["hist_spend"]),NUM2)]:
        put(ws,r,ord(col)-64,val,fmt=fmt)
    put(ws,r,11,(f'=COUNTIFS({ORDER_B},$A{r},{ORDER_F},"基线期")',m["base_n"]),fmt=INT)
    put(ws,r,12,(f'=COUNTIFS({ORDER_B},$A{r},{ORDER_F},"评估期")',m["eval_n"]),fmt=INT)
    put(ws,r,13,(f'=IF(K{r}>0,1,0)',m["base_rep"]),fmt=INT)
    put(ws,r,14,(f'=IF(L{r}>0,1,0)',m["eval_rep"]),fmt=INT)
    put(ws,r,15,m["face"] if m["group"]=="实验组" else 0,fmt=INT)
    put(ws,r,16,(f'=SUMIFS({ORDER_I},{ORDER_B},$A{r})',m["coupon_amt"]),fmt=NUM2)
    put(ws,r,17,("成功" if m["touch_ok"] else "失败") if m["group"]=="实验组" else "未触达")
    put(ws,r,18,(1 if m["touch_ok"] else 0) if m["group"]=="实验组" else 0,fmt=INT)
for col,wd in zip("ABCDEFGHIJKLMNOPQR",[10,8,8,8,9,10,12,10,10,12,10,10,10,10,8,12,10,10]):
    ws.column_dimensions[col].width=wd
# 订单快照：标题258 / 表头259 / 数据260..341
oh=["订单号","客户ID","失活层","券档","分组","窗口","下单日期","订单金额","券抵扣金额","券订单标记","窗口边界核验"]
ws.cell(258,1,"订单明细快照（附件04逐单镜像；基线期34+评估期48=82笔）").font=TF; ws.merge_cells("A258:K258")
for j,h in enumerate(oh,1): put(ws,259,j,h,bold=True,fill=HDR)
for i,o in enumerate(orders):
    r=O0+i
    inwin = (BASE_START <= o["odate"] <= BASE_END) if o["window"]=="基线期" else (EVAL_START <= o["odate"] <= EVAL_END)
    vals=[o["oid"],o["cid"],o["layer"],o["cpn"],o["group"],o["window"],o["odate"],
          float(o["amount"]),float(o["disc"]),o["cpn_flag"],"一致" if inwin else "不一致"]
    for j,v in enumerate(vals,1):
        fmt = "yyyy-mm-dd" if j==7 else NUM2 if j in (8,9) else INT if j==9 else None
        put(ws,r,j,v,fmt=fmt)
for col,wd in zip("ABCDEFGHIJK",[12,10,8,9,8,9,12,11,11,11,13]): ws.column_dimensions[col].width=max(ws.column_dimensions[col].width or 0,wd)
ws.freeze_panes="A4"
save_cached(wb,os.path.join(DEL,"私域社群召回增量评估报告.xlsx"))

# ---------- deliverable post-checks: formula set, semantics, cached readback ----------
DLV_NAME="私域社群召回增量评估报告.xlsx"; DLV_PATH=os.path.join(DEL,DLV_NAME)
formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
wbv=openpyxl.load_workbook(DLV_PATH,data_only=True)
errs=[]
for (s,coord),exp in EXPECT.items():
    got=wbv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-6)
    if not ok: errs.append((s,coord,exp,got))
assert not errs,errs[:15]
# 抽查关键结论单元格（readback）
assert wbv["评估结论总览"]["B16"].value==115
assert wbv["评估结论总览"]["B19"].value==26
assert wbv["增量测算"]["D10"].value is not None and abs(wbv["增量测算"]["D10"].value-inc_rate_all)<1e-9
assert wbv["分层ROI对比"]["J10"].value=="推广"
assert wbv["分层ROI对比"]["H10"].value is not None and abs(wbv["分层ROI对比"]["H10"].value-roi_all)<1e-6
assert wbv["数据质量核验"]["E19"].value=="通过"
# XML cache presence: every formula cell must carry a cached <v>
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(DLV_PATH) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
print(f"OK deliverable formulas={formula_count} cached={cached} max_semantic_err={formula_semantics_max_error:.3e} readback_clean")

# ================= stats / spec / TASK.md / docs / brand scan =================
TODAY=date.today().isoformat()
verdict_dist={v:sum(1 for s in STRAT.values() if s["verdict"]==v) for v in ("推广","观察优化","暂停调整")}
strata_ids={v:"、".join(f"{l}·{LAYER_NAME[l]}·{c}" for l,c in STRATA if STRAT[(l,c)]["verdict"]==v) for v in ("推广","观察优化","暂停调整")}
stats_core={
 "customers":240,"experiment":T_ALL["n"],"control":C_ALL["n"],"strata":6,
 "strata_each":40,"per_stratum":f"实验{N_T}+对照{N_C}",
 "orders":len(orders),"orders_base":len(ORDER_BASE),"orders_eval":len(ORDER_EVAL),
 "touch_rows":len(touches),"coupon_rows":len(coupons),
 "touch_ok":T_ALL["touch_ok"],"touch_fail":T_ALL["n"]-T_ALL["touch_ok"],
 "coupon_used":T_ALL["cpn_used"],"coupon_amt":T_ALL["cpn_amt"],
 "eval_rep_T":T_ALL["eval_rep"],"eval_rep_C":C_ALL["eval_rep"],
 "eval_orders_T":T_ALL["eval_orders"],"eval_orders_C":C_ALL["eval_orders"],
 "eval_gmv_T":T_ALL["eval_gmv"],"eval_gmv_C":C_ALL["eval_gmv"],
 "base_rep_T":T_ALL["base_rep"],"base_rep_C":C_ALL["base_rep"],
 "base_orders_T":T_ALL["base_orders"],"base_orders_C":C_ALL["base_orders"],
 "inc_rep":inc_rep_all,"inc_rate":inc_rate_all,"inc_gmv":float(inc_gmv_all),
 "inc_margin":float(inc_margin_all),"total_cost":float(total_cost_all),
 "cpn_cost":float(cpn_cost_all),"seat_cost":float(seat_all),"fixed_cost":float(fixed_all),
 "roi":roi_all,"net":float(net_all),"verdict":verdict_all,"verdict_dist":verdict_dist,
 "strata_ids":strata_ids,
 "strata_detail":{f"{l}-{c}":{"inc_rep":STRAT[(l,c)]["inc_rep"],"inc_gmv":STRAT[(l,c)]["inc_gmv"],
   "cpn_cost":STRAT[(l,c)]["cpn_cost"],"seat":STRAT[(l,c)]["seat"],"fixed":STRAT[(l,c)]["fixed"],
   "total_cost":STRAT[(l,c)]["total_cost"],"inc_margin":STRAT[(l,c)]["inc_margin"],
   "roi":STRAT[(l,c)]["roi"],"net":STRAT[(l,c)]["net"],"verdict":STRAT[(l,c)]["verdict"]} for l,c in STRATA},
 "balance":{l:{"t_rep":BAL[l]["t_rep"],"c_rep":BAL[l]["c_rep"],"t_rate":BAL[l]["t_rate"],"c_rate":BAL[l]["c_rate"],"diff":BAL[l]["diff"]} for l in BAL},
 "deliverables":[DLV_NAME],
 "attachments":["附件01_增量评估任务书与口径规则.xlsx","附件02_实验分组与客户名单.xlsx","附件03_社群触达与券台账.xlsx","附件04_复购订单台账.xlsx","附件05_分层维度与判定矩阵.xlsx"],
}

skill_desc="客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。"
roles="CRM数据分析师、增长分析师、私域运营、绩效分析专员、会员运营"
ability="评估召回活动增量效果 ||| 构建增量评估口径 ||| 分层复盘与ROI核算 ||| 数据质量与口径核验 [3/6]"

prompt=f"""你是{COMPANY}私域运营部数据分析师。2026-11-16品牌在企微社群对沉睡会员执行了「社群券召回」战役：按失活层级与券档分层，从240名沉睡会员中抽取实验组120人推送社群券并做社群触达，对照组120人不触达；基线期2026-10-17至2026-11-15用于核验两组自然复购基线是否均衡，评估期2026-11-16至2026-12-15为增量观察窗，数据冻结日2026-12-16。请对本次私域社群召回做增量效果评估，输出《私域社群召回增量评估报告.xlsx》，供战役复盘、券档与分层预算分配及下轮私域召回策略迭代使用。

现提供：附件01增量评估任务书与口径规则（有效订单/基线期与评估期/复购/增量/ROI口径、分层定义与成本参数、数据质量规则）；附件02实验分组与客户名单（240名沉睡会员快照，含失活层级、券档、实验/对照分组、会员等级、社群编号）；附件03社群触达与券台账（120条触达明细+120张社群券发放核销记录）；附件04复购订单台账（82笔基线期与评估期订单，含窗口、实付、券抵扣、券订单标记）；附件05分层维度与判定矩阵（6分层定义、ROI判定阈值、统计闭合口径）。

请完成：①按附件01口径构建增量评估口径：ITT按分组分析（触达失败不剔除），复购=评估期内≥1笔有效订单，自然复购基线=对照组评估期表现，基线期订单不计入增量仅用于随机化平衡校验；②实验组（120人）与对照组（120人）分别核算评估复购人数、复购率、评估GMV、券核销，按等规模直接相减计算增量复购率/增量人数/增量GMV/增量毛利（增量毛利=增量GMV×45%）；③按失活层级（L1轻度90~179天/L2中度180~299天/L3深度300~400天）×券档（20元券/50元券）6分层复盘，每层输出两组人数、复购、率、GMV、券成本、坐席成本与增量；④核算分层总成本（券核销成本+坐席触达成本=成功触达数×3.00元+固定活动成本600.00元按实验组人数分摊）与增量ROI（增量毛利÷总成本）及净收益，按ROI≥1.5推广/1.0~1.5观察优化/<1.0暂停调整分层判定；⑤完成客户分组、触达券台账、订单窗口、分层增量、成本与金额勾稽核验，所有勾稽差为0，并输出分层判定与复盘建议。

注意：本题评估私域社群渠道（企微社群+社群券）的召回增量，不评价全渠道召回（短信/推送另案评估）；对照组未触达，其评估期复购即自然复购基线，基线期订单不计入增量。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；240名客户、82笔订单、120条触达、120张券的全部数字须可由附件01~05独立复算。"""

golden=f"""《私域社群召回增量评估报告》目标结论
（{ENTITY} · 企微社群沉睡会员召回战役 · 触达执行日2026-11-16 · 评估期2026-11-16~2026-12-15）

一、总体结论
沉睡会员240名按失活层级×券档分为6分层，每分层实验20人+对照20人。实验组120人触达成功115人（触达成功率95.833333%），发放社群券120张、核销26张（核销率21.666667%）、核销金额1,060.00元。评估期实验组复购30人（复购率25.000000%）、评估GMV 12,264.27元；对照组复购11人（复购率9.166667%）、评估GMV 4,850.90元。增量复购率15.833333%、增量人数19人、增量GMV 7,413.37元、增量毛利3,336.02元。

二、成本与ROI
总成本2,005.00元=券核销成本1,060.00元+坐席触达成本348.00元（115次成功触达×3.00元）+固定活动成本600.00元（按实验组人数均摊，各分层100.00元）。增量ROI=增量毛利÷总成本=1.6639，增量净收益1,331.02元，总体判定推广。

三、分层判定
6分层ROI判定：推广3层（L2·中度沉睡·20元券ROI3.3544、L3·深度沉睡·50元券ROI1.9892、L1·轻度沉睡·20元券ROI2.3147）、观察优化1层（L2·中度沉睡·50元券ROI1.4700）、暂停调整2层（L1·轻度沉睡·50元券ROI0.5105、L3·深度沉睡·20元券ROI0.8271）。券档与失活深度存在交互：中度沉睡对20元券、深度沉睡对50元券增量效率最高；轻度沉睡对50元券边际递减、深度沉睡对20元券力度不足。

四、随机化平衡与数据质量核验
基线期（2026-10-17~11-15）实验组复购16人、对照组13人；按失活层校验基线复购率差异，L1/L2/L3层差值均为2.5个百分点（≤10pp），随机化平衡通过。订单82笔=基线期34+评估期48；券核销订单数26=核销客户数26；券抵扣合计1,060.00元=客户核销金额合计；分层成本合计=总体成本，分层增量合计=总体增量，所有勾稽差为0。

五、交付要求
交付物须保留240名客户分组快照、6分层×2组明细、增量测算、分层ROI判定、数据质量核验与复盘建议；所有数字可由附件01~05独立复算。"""

steps=[
 "锁定口径：以附件01为准，基线期2026-10-17~11-15、评估期2026-11-16~12-15、复购=评估期≥1笔有效订单、增量=实验组值-对照组值（等规模直接相减）、增量毛利=增量GMV×45%、ROI=增量毛利÷总成本、判定阈值≥1.5/1.0。",
 "构建实验总体：按附件02确认240名客户、6分层各40人（实验20+对照20）、实验组120+对照组120闭合；用基线期订单核验各失活层基线复购率差异≤10pp。",
 "复算触达与券：按附件03核对触达台账120行=实验组数、券台账120行=实验组数，汇总触达成功115人、券核销26张、核销金额1,060.00元。",
 "复算复购与GMV：关联附件04订单按客户×窗口聚合，得实验组评估复购30人/GMV12,264.27元、对照组11人/4,850.90元，计算增量人数19人、增量GMV7,413.37元、增量毛利3,336.02元。",
 "分层复盘与ROI：按失活层×券档6分层输出两组指标与增量，核算券核销+坐席（115×3.00=348.00元）+固定分摊（各100.00元）成本，计算分层ROI并按阈值判定推广/观察/暂停。",
 "闭合与建议：完成客户分组、台账行数、订单窗口、券勾稽、分层合计=总体的全部核验（差异=0），输出总体判定推广与分层复盘建议。",
]

rubrics=[
 ["增量评估口径构建正确","须按附件01口径：ITT按分组分析（触达失败不剔除）、复购=评估期≥1笔有效订单、自然复购基线=对照组评估期表现、基线期订单不计入增量、增量=实验组值-对照组值（等规模直接相减）、增量毛利=增量GMV×45%","增量口径决定结论可比性；触达失败剔除或把基线期计入增量都会系统性高估效果","附件01口径规则、附件02分组名单、交付物评估说明/增量测算","增量复购率15.833333%、增量人数19人、增量GMV7,413.37元、增量毛利3,336.02元，容差±0.01","允许把自然基线写作对照组复购率并说明等规模直接相减，不得改用比率缩放","把基线期订单计入增量、剔除触达失败客户或用全量会员做分母——口径错误，增量失真"],
 ["实验分组与样本闭合正确","240名客户=实验组120+对照组120；6分层（L1/L2/L3×20元券/50元券）各40人=实验20+对照20；触达台账120行=实验组数、券台账120行=实验组数","分组闭合是增量可比的前提；分层不均会破坏随机化与分层ROI可比性","附件02分组名单、附件03台账、交付物分组口径复核/数据质量核验","各分层40人（20+20），触达/券台账各120行，容差±0","允许调整列顺序或增列平衡性指标，但分组计数必须可由名单独立复算","分组人数对不上、某分层缺对照组或把对照组纳入触达——分组错误"],
 ["自然复购基线剔除与随机化平衡正确","基线期2026-10-17~11-15订单仅用于平衡校验不计入增量；按失活层校验实验/对照基线复购率差异，L1/L2/L3差值均为2.5pp（≤10pp）判定平衡","自然基线剔除避免把战役前的自然复购误算为增量；平衡校验确认分组随机有效","附件04订单窗口字段、附件01基线期规则、交付物分组口径复核","基线期订单34笔、实验组基线复购16人、对照组13人；层间差值0.025，容差±0.001","允许用pp或百分数表示差值，但须说明阈值≤10pp及三层均衡结论","把基线期订单计入增量GMV/复购，或漏做随机化平衡校验——基线处理错误"],
 ["触达执行与券核销核算正确","企微社群触达120条（成功115、失败5、成功率95.833333%）；社群券发放120张、核销26张（核销率21.666667%）、核销金额1,060.00元；券核销订单数=核销客户数=26","私域社群渠道的触达成功率与券核销率是成本与效果的核心驱动，须与台账逐行勾稽","附件03触达与券台账、交付物评估结论总览/数据质量核验","触达成功115人、券核销26张/1,060.00元，券订单数=核销客户数，容差±0","允许把触达方式合并表述，但成功/失败计数与券核销金额必须与台账一致","触达失败客户被剔除出实验组、券核销金额≠订单抵扣合计或把未核销券计入成本——触达券核算错误"],
 ["增量复购与GMV测算正确","实验组评估复购30人（25.000000%）、评估GMV12,264.27元；对照组复购11人（9.166667%）、评估GMV4,850.90元；增量人数19人、增量GMV7,413.37元","增量=实验-对照（等规模）是本题核心计算；复购率、人数、GMV须分层合计=总体","附件04评估期订单、交付物增量测算","增量复购率15.833333%、增量人数19人、增量GMV7,413.37元，容差±0.01","允许增列人均GMV/客单价，但增量三要素须与分层合计一致","用比率缩放（实验N×对照率）替代直接相减、把对照组当增量或分层合计≠总体——增量测算错误"],
 ["成本构成与ROI核算正确","总成本2,005.00元=券核销1,060.00+坐席348.00（115×3.00）+固定600.00（按实验组人数分摊、各分层100.00）；增量毛利=增量GMV×45%=3,336.02元；ROI=增量毛利÷总成本=1.6639；净收益1,331.02元","成本三要素与分摊口径决定ROI可比性；券核销、坐席单价、固定分摊任一错则ROI失真","附件01成本参数、附件03券台账、交付物分层ROI对比","总成本2,005.00元、增量毛利3,336.02元、ROI1.6639、净收益1,331.02元，金额容差±0.01、ROI容差±0.0001","允许固定成本按触达成功数或券档加权分摊，但须在口径中写明且分层合计=总体","漏计券核销成本、坐席按120全量而非115成功触达计、固定成本未分摊或重复计券让利——成本ROI错误"],
 ["分层ROI判定分支正确","6分层按ROI≥1.5推广/1.0~1.5观察优化/<1.0暂停调整判定：推广3层（L2·20元券3.3544、L3·50元券1.9892、L1·20元券2.3147）、观察优化1层（L2·50元券1.4700）、暂停调整2层（L1·50元券0.5105、L3·20元券0.8271）；总体ROI1.6639判定推广","分层判定把总体结论落到可执行的券档×失活层预算决策，是复盘的核心产出","附件05判定矩阵、交付物分层ROI对比/复盘建议","推广3+观察1+暂停2=6层；总体判定推广，容差±0","允许调整判定阈值表述但须与附件05一致；增量GMV≤0一律暂停","只给总体判定不给分层、阈值用错（如≥1.0即推广）或分层ROI与明细不一致——判定错误"],
 ["数据质量与勾稽闭合正确","客户240=实验120+对照120；订单82=基线34+评估48；券核销订单数26=核销客户数26；券抵扣合计1,060.00=客户核销金额合计；评估GMV勾稽12,264.27+4,850.90=17,115.17；分层成本/增量合计=总体，所有勾稽差=0","勾稽闭合是报告可审计的底线；任一差异非零说明口径或数据存在断点","附件04订单台账、交付物数据质量核验","基线34+评估48=82笔；核销26=26；券抵扣1,060.00=1,060.00；分层合计=总体，差异=0","允许增加更多校验行，但已有勾稽必须全部闭合且差异=0","订单窗口边界越界、券核销与订单抵扣对不上、分层合计≠总体或勾稽差非零——核验失败"],
 ["私域社群渠道差异化与复盘洞察正确","须体现私域社群（企微社群+社群券）渠道特性：券档×失活深度交互（中度沉睡对20元券、深度沉睡对50元券效率最高）、轻度沉睡对50元券边际递减、触达失败5人补触达、对照组自然基线纳入下周期监测；并与全渠道口径区分","本题是私域社群召回增量，与全渠道（短信/推送）口径不同；券档交互与自然基线是私域券召回的关键洞察","交付物复盘建议、分层ROI对比、评估说明","须至少引用具体分层ROI/增量人数/券核销数等实算数字，不得空泛","允许提出券面额优化、触达补救、自然基线监测等任一等价洞察，但须有数据支撑","只复述总体结论、无分层/券档/触达维度洞察或建议绕过实验直接全量投放——洞察不足"],
 ["报告完整性与可复算性（加分项）","交付物8表齐全（评估结论总览/分组口径复核/分层分组明细/增量测算/分层ROI对比/数据质量核验/复盘建议/评估说明），含真实公式与OOXML缓存、快照可回溯；所有数字可由附件01~05独立复算","加分项考察把增量底稿转化为可审计、可执行、可迭代的私域召回评估报告的能力","交付物全部工作表、附件01~05","8表齐全、公式+缓存齐全、勾稽差=0；关键数字与stats一致","允许调整表结构，但须保留分组口径、分层明细、增量测算、ROI判定、核验与复盘各模块","缺表、只有结论无过程、公式无缓存或关键数字无法由附件复算——完整性不足"],
]

spec={
 "tid":TID,"s2":"客户流失预警与召回工作流","s3":"评估客户召回增量效果","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability":ability,
 "qualification":"8年私域运营与CRM数据分析经验，主导过企微社群召回与会员生命周期运营；熟悉实验组/对照组增量口径、ITT分析、自然复购基线剔除、基线期与评估期窗口设计、分层复盘、ROI核算（券核销成本、坐席触达成本、固定成本分摊）、社群券券档策略与沉睡会员召回；能够把会员级台账、触达券记录与订单长表转化为可审计、可复算、可执行的私域召回增量评估报告。",
 "prompt":prompt,
 "attach_list":"附件01_增量评估任务书与口径规则.xlsx；附件02_实验分组与客户名单.xlsx；附件03_社群触达与券台账.xlsx；附件04_复购订单台账.xlsx；附件05_分层维度与判定矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为私域社群召回增量评估不是单表汇总。附件01固化ITT口径、基线期/评估期窗口、复购定义、增量公式、成本参数与ROI判定阈值；附件02提供240名沉睡会员的失活层级、券档、实验/对照分组与社群归属；附件03提供120条企微社群触达明细与120张社群券发放核销记录；附件04提供82笔基线期与评估期订单及券抵扣明细；附件05提供6分层定义、ROI判定矩阵与统计闭合口径。缺任一附件，分组闭合、券核销勾稽、窗口边界、分层增量或成本分摊均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":f"{DLV_NAME}（deliverables/，8个工作表：评估结论总览/分组口径复核/分层分组明细/增量测算/分层ROI对比/数据质量核验/复盘建议/评估说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出窗口、成本参数、触达券与增量结论；分组口径复核给出口径规则、6分层×2组人数矩阵与随机化平衡；分层分组明细保留6分层×2组的触达、券、复购、GMV与坐席成本；增量测算按等规模直接相减计算增量人数/GMV/毛利；分层ROI对比核算三项成本与推广/观察/暂停判定；数据质量核验闭合分组、台账、订单、券勾稽；复盘建议给出分层券档与触达补救洞察；评估说明保存客户与订单源数据快照。该底稿是私域召回复盘与下轮券档策略的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"私域运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="评估召回活动增量效果 \\|\\|\\| 构建增量评估口径 \\|\\|\\| 分层复盘与ROI核算 \\|\\|\\| 数据质量与口径核验 [3/6]"
task_md=f'''---
title: 评估客户召回增量效果 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估客户召回增量效果 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 评估客户召回增量效果 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 企微社群沉睡会员召回战役（私域社群渠道+社群券）。触达执行日2026-11-16，基线期2026-10-17~11-15核验自然复购基线，评估期2026-11-16~12-15为增量观察窗，数据冻结日2026-12-16。对象240名沉睡会员按失活层级（L1/L2/L3）×券档（20元券/50元券）分6层，每层实验20+对照20。任务链路为增量口径构建→分组与基线核验→触达券核算→增量复购/GMV测算→分层ROI判定→勾稽闭合与复盘建议。

## 与同波其他题区隔

- 本题只做**私域社群渠道（企微社群+社群券）的召回增量评估**，不覆盖全渠道（短信/APP推送另案评估，见同波T1）。
- 核心证据是实验/对照等规模分组、基线期自然复购剔除、社群券发放核销、坐席触达成本与固定成本分摊。
- 增量口径为等规模直接相减（实验−对照），非比率缩放；ROI分层判定为推广/观察优化/暂停调整三档。
- 场景锚点为企微社群券档召回（20元券/50元券），不是短信推送全渠道战役或沉睡客户预警建模。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组二契约；`ability` 为 `[3/6]` 异常形态，spec 仅写 `ability` 字段逐字原文，不设 `ability_options`/`ability_pick`。能力串保持原文 `[3/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 客户：240名；实验组{stats_core["experiment"]}人、对照组{stats_core["control"]}人；6分层各{stats_core["strata_each"]}人（实验{N_T}+对照{N_C}）。
- 触达：{stats_core["touch_rows"]}条，成功{stats_core["touch_ok"]}人、失败{stats_core["touch_fail"]}人；券{stats_core["coupon_rows"]}张，核销{stats_core["coupon_used"]}张/金额{stats_core["coupon_amt"]:.2f}元。
- 增量：实验复购{stats_core["eval_rep_T"]}人 vs 对照{stats_core["eval_rep_C"]}人，增量人数{stats_core["inc_rep"]}人、增量复购率{stats_core["inc_rate"]*100:.6f}%、增量GMV{stats_core["inc_gmv"]:.2f}元、增量毛利{stats_core["inc_margin"]:.2f}元。
- 成本与ROI：总成本{stats_core["total_cost"]:.2f}元（券{stats_core["cpn_cost"]:.2f}+坐席{stats_core["seat_cost"]:.2f}+固定{stats_core["fixed_cost"]:.2f}）；ROI{stats_core["roi"]:.4f}、净收益{stats_core["net"]:.2f}元、总体判定{stats_core["verdict"]}。
- 分层判定：推广{verdict_dist["推广"]}层、观察优化{verdict_dist["观察优化"]}层、暂停调整{verdict_dist["暂停调整"]}层。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error:.2e}。

## 产物清单

- `attachments/`（5）：附件01_增量评估任务书与口径规则.xlsx、附件02_实验分组与客户名单.xlsx、附件03_社群触达与券台账.xlsx、附件04_复购订单台账.xlsx、附件05_分层维度与判定矩阵.xlsx
- `deliverables/`（1）：{DLV_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 评估客户召回增量效果 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估客户召回增量效果

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 评估客户召回增量效果 |
| 场景 | 企微社群沉睡会员召回：失活层×券档6分层实验/对照增量评估、ROI分层判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：评估召回活动增量效果、构建增量评估口径、分层复盘与ROI核算、数据质量与口径核验（[3/6] 异常形态，ability 逐字）。
- meta_hit=true；difficulty=high；online=false。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 渠道：企微社群（社群公告+私聊券提醒）+社群券（20元券/50元券），私域召回。
- 窗口：基线期2026-10-17~11-15（自然复购基线，不计入增量）；评估期2026-11-16~12-15；数据冻结2026-12-16。
- 对象：240名沉睡会员，失活层L1(90~179天)/L2(180~299天)/L3(300~400天)×券档=6分层，每层实验20+对照20。
- 口径：ITT按分组（触达失败不剔除）；复购=评估期≥1笔有效订单；增量=实验−对照（等规模直接相减）；增量毛利=增量GMV×45%。
- 成本：券核销+坐席（成功触达×3.00元）+固定600元按实验组人数分摊；ROI=增量毛利÷总成本；判定≥1.5推广/1.0~1.5观察/＜1.0暂停。

## 与同波题目的实质区隔

本题是「评估客户召回增量效果」P1题的私域社群渠道变体（T2），与同波T1（7709037467470434084，全渠道短信+APP推送、720会员、9层沉睡×价值、14天观察窗、比率缩放增量、ROI已回本判定）实质区隔：本题为企微社群+社群券、240客户、6层失活×券档、30天评估期、等规模直接相减增量、推广/观察/暂停三档判定。与流失预警建模题相比，本题只做召回增量评估不做流失预测；与全渠道评估相比，本题聚焦私域券档策略。

## 关键数字（stats.json实算）

- 分组：实验{stats_core["experiment"]}+对照{stats_core["control"]}=240；6分层各40（20+20）。
- 触达券：触达{stats_core["touch_rows"]}条成功{stats_core["touch_ok"]}；券{stats_core["coupon_rows"]}张核销{stats_core["coupon_used"]}张/{stats_core["coupon_amt"]:.2f}元。
- 增量：人数{stats_core["inc_rep"]}、复购率{stats_core["inc_rate"]*100:.6f}%、GMV{stats_core["inc_gmv"]:.2f}元、毛利{stats_core["inc_margin"]:.2f}元。
- ROI：总成本{stats_core["total_cost"]:.2f}元、ROI{stats_core["roi"]:.4f}、净收益{stats_core["net"]:.2f}元、判定{stats_core["verdict"]}；分层推广{verdict_dist["推广"]}/观察{verdict_dist["观察优化"]}/暂停{verdict_dist["暂停调整"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error:.2e}。

## 产物清单

- attachments/：附件01_增量评估任务书与口径规则.xlsx、附件02_实验分组与客户名单.xlsx、附件03_社群触达与券台账.xlsx、附件04_复购订单台账.xlsx、附件05_分层维度与判定矩阵.xlsx
- deliverables/：{DLV_NAME}（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"recall_date":RECALL_DATE.isoformat(),
 "base_start":BASE_START.isoformat(),"base_end":BASE_END.isoformat(),
 "eval_start":EVAL_START.isoformat(),"eval_end":EVAL_END.isoformat(),"cutoff":CUTOFF.isoformat(),
 "margin_rate":float(MARGIN),"seat_cost_per_touch":float(SEAT_COST),"fixed_cost":float(FIXED_COST),
 "strata":6,"stratum_size":40,"roi_thresholds":{"推广":1.5,"观察优化":1.0},
 "formula_count":formula_count,"formula_cached_count":cached,
 "formula_readback_errors":0,"formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","inc_rep":stats_core["inc_rep"],"roi":stats_core["roi"],"verdict":stats_core["verdict"],"verdict_dist":verdict_dist},ensure_ascii=False))

