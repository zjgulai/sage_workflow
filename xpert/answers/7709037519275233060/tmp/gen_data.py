#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037519275233060 退货逆向履约工作流·识别退货收货差异。棉朵BloomBaby 退货仓收货差异核验。"""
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

TID = "7709037519275233060"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BATCH = "2026-11退货收货差异核验批次"
RECV_START, RECV_END = date(2026, 11, 16), date(2026, 11, 20)
VERIFY_DATE = date(2026, 11, 30)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 基础主数据 ----------
# sku, 品名, 类目, 销售单价(元)
SKU_ROWS = [
 ("SKU-BN-1001","宽口径自然 lh 奶瓶 240ml","奶瓶","89.00"),
 ("SKU-BN-1002","防胀气奶瓶 160ml","奶瓶","79.00"),
 ("SKU-DP-2001","纸尿裤 NB 码 42 片","纸尿裤","129.00"),
 ("SKU-DP-2002","纸尿裤 M 码 38 片","纸尿裤","139.00"),
 ("SKU-WC-3001","婴儿湿巾 80 抽×6 包","湿巾","59.00"),
 ("SKU-FB-4001","辅食碗+硅胶勺套装","辅食","69.00"),
 ("SKU-AP-5001","安抚毛巾三件套","洗护","49.00"),
 ("SKU-SB-6001","恒温调奶器","喂养电器","199.00"),
]
SKU_PRICE = {s: D(p) for s, _n, _c, p in SKU_ROWS}
# 配件编码, 名称, 单价(元), 适用说明
ACC_ROWS = [
 ("ACC-CHG","充电器","29.00","电器类随附"),
 ("ACC-CBL","数据线","19.00","电器类随附"),
 ("ACC-MAN","说明书","5.00","全品类随附"),
 ("ACC-SCOOP","量勺","8.00","辅食套装随附"),
 ("ACC-SEAL","密封圈","12.00","调奶器随附"),
]
ACC_PRICE = {c: D(p) for c, _n, p, _u in ACC_ROWS}
# 等级, 级别名称, 残值率, 处置口径
GRADE_ROWS = [
 ("S","全新可回架","1.00","原价回库上架"),
 ("A","可售","0.90","回架销售"),
 ("B","残品","0.60","折价处理"),
 ("C","报废","0.00","报废核销"),
]
GRADE_RATE = {g: D(r) for g, _n, r, _d in GRADE_ROWS}
GRADE_NOTE = {g: d for g, _n, _r, d in GRADE_ROWS}

# ---------- RMA 主数据 ----------
# rma -> (原订单号, 买家, 退货原因)
RMAS = {
 "RMA-2601": ("O-88001","糯米妈妈","尺码不合"),
 "RMA-2602": ("O-88007","南瓜爸爸","质量问题"),
 "RMA-2603": ("O-88012","苔藓妈妈","不想要了"),
 "RMA-2604": ("O-88019","云朵爸爸","发错货"),
 "RMA-2605": ("O-88023","小满妈妈","质量问题"),
 "RMA-2606": ("O-88031","青柠爸爸","七天无理由"),
 "RMA-2607": ("O-88040","桃桃妈妈","不想要了"),
 "RMA-2608": ("O-88055","星星爸爸","质量问题"),
 "RMA-2609": ("O-88061","白桃妈妈","尺码不合"),
 "RMA-2610": ("O-88077","布丁爸爸","其他"),
}
# 生命周期台账：rma, 状态, 申请日期, 授权日期, 签收日期, 备注
LIFECYCLE = [
 ("RMA-2601","收货质检中",dt("2026-11-05"),dt("2026-11-06"),dt("2026-11-16"),"常规退货"),
 ("RMA-2602","收货质检中",dt("2026-11-06"),dt("2026-11-07"),dt("2026-11-16"),"常规退货"),
 ("RMA-2603","收货质检中",dt("2026-11-07"),dt("2026-11-08"),dt("2026-11-17"),"常规退货"),
 ("RMA-2604","收货质检中",dt("2026-11-08"),dt("2026-11-09"),dt("2026-11-17"),"常规退货"),
 ("RMA-2605","收货质检中",dt("2026-11-09"),dt("2026-11-10"),dt("2026-11-18"),"常规退货"),
 ("RMA-2606","收货质检中",dt("2026-11-10"),dt("2026-11-11"),dt("2026-11-18"),"常规退货"),
 ("RMA-2607","收货质检中",dt("2026-11-11"),dt("2026-11-12"),dt("2026-11-19"),"常规退货"),
 ("RMA-2608","收货质检中",dt("2026-11-12"),dt("2026-11-13"),dt("2026-11-19"),"常规退货"),
 ("RMA-2609","收货质检中",dt("2026-11-13"),dt("2026-11-14"),dt("2026-11-20"),"常规退货"),
 ("RMA-2610","收货质检中",dt("2026-11-14"),dt("2026-11-15"),dt("2026-11-20"),"常规退货"),
 ("RMA-2611","已取消",dt("2026-11-10"),dt("2026-11-11"),None,"客户撤销退货，RMA 关闭，无授权明细"),
]
LC_STATUS = {r[0]: r[1] for r in LIFECYCLE}

# RMA 授权明细（预期）：rma, line, sku, qty, egrade, acc1, acc2, acc3
EXPECTED = [
 ("RMA-2601","L1","SKU-BN-1001",2,"S","ACC-CHG","ACC-MAN",""),
 ("RMA-2601","L2","SKU-WC-3001",3,"A","ACC-MAN","",""),
 ("RMA-2601","L3","SKU-FB-4001",1,"S","ACC-SCOOP","",""),
 ("RMA-2602","L1","SKU-DP-2002",2,"S","ACC-MAN","",""),
 ("RMA-2602","L2","SKU-AP-5001",1,"A","ACC-MAN","",""),
 ("RMA-2602","L3","SKU-SB-6001",1,"S","ACC-CHG","ACC-CBL",""),
 ("RMA-2603","L1","SKU-BN-1002",1,"S","ACC-CBL","ACC-MAN",""),
 ("RMA-2603","L2","SKU-WC-3001",2,"A","ACC-MAN","",""),
 ("RMA-2603","L3","SKU-FB-4001",1,"A","ACC-SCOOP","ACC-MAN",""),
 ("RMA-2604","L1","SKU-DP-2001",2,"S","ACC-MAN","",""),
 ("RMA-2604","L2","SKU-WC-3001",1,"S","ACC-MAN","",""),
 ("RMA-2604","L3","SKU-AP-5001",2,"A","ACC-MAN","",""),
 ("RMA-2605","L1","SKU-BN-1001",1,"S","ACC-CHG","ACC-MAN",""),
 ("RMA-2605","L2","SKU-DP-2001",1,"A","ACC-MAN","",""),
 ("RMA-2605","L3","SKU-WC-3001",2,"S","ACC-MAN","",""),
 ("RMA-2606","L1","SKU-SB-6001",1,"A","ACC-CHG","ACC-CBL",""),
 ("RMA-2606","L2","SKU-FB-4001",1,"S","ACC-SCOOP","ACC-MAN",""),
 ("RMA-2606","L3","SKU-BN-1002",2,"A","ACC-CBL","ACC-MAN",""),
 ("RMA-2607","L1","SKU-AP-5001",1,"S","ACC-MAN","",""),
 ("RMA-2607","L2","SKU-WC-3001",3,"A","ACC-MAN","",""),
 ("RMA-2607","L3","SKU-DP-2002",1,"S","ACC-MAN","",""),
 ("RMA-2608","L1","SKU-BN-1001",2,"A","ACC-CHG","ACC-MAN",""),
 ("RMA-2608","L2","SKU-DP-2001",1,"S","ACC-MAN","",""),
 ("RMA-2608","L3","SKU-FB-4001",1,"A","ACC-SCOOP","",""),
 ("RMA-2609","L1","SKU-WC-3001",2,"S","ACC-MAN","",""),
 ("RMA-2609","L2","SKU-AP-5001",2,"A","ACC-MAN","",""),
 ("RMA-2609","L3","SKU-SB-6001",1,"S","ACC-CHG","ACC-CBL",""),
 ("RMA-2610","L1","SKU-DP-2002",1,"A","ACC-MAN","",""),
 ("RMA-2610","L2","SKU-BN-1002",1,"S","ACC-CBL","ACC-MAN",""),
 ("RMA-2610","L3","SKU-WC-3001",1,"S","ACC-MAN","",""),
]

# 实收质检明细：batch, rma, line, sku, qty, rdate, rgrade, acc1, acc2, acc3, remark
# 收货批次：TH-20261116-01 / 17-01 / 18-01 / 19-01 / 20-01
RECEIVED = [
 ("TH-20261116-01","RMA-2601","L1","SKU-BN-1001",2,dt("2026-11-16"),"S","ACC-CHG","ACC-MAN","","外箱完好，清点相符"),
 ("TH-20261116-01","RMA-2601","L2","SKU-WC-3001",2,dt("2026-11-16"),"A","ACC-MAN","","","清点实收 2 包，面单 3 包"),
 ("TH-20261116-01","RMA-2601","L3","SKU-FB-4001",1,dt("2026-11-16"),"S","ACC-SCOOP","ACC-MAN","","随附量勺与说明书"),
 ("TH-20261116-01","RMA-2602","L1","SKU-DP-2002",2,dt("2026-11-16"),"S","ACC-MAN","","","外箱完好，清点相符"),
 ("TH-20261116-01","RMA-2602","L2","SKU-AP-5001",1,dt("2026-11-16"),"A","ACC-MAN","","","清点相符"),
 ("TH-20261116-01","RMA-2602","L3","SKU-SB-6001",1,dt("2026-11-16"),"B","ACC-CHG","","","机身外壳划痕，按 B 级入库，未见数据线"),
 ("TH-20261117-01","RMA-2603","L1","SKU-BN-1001",1,dt("2026-11-17"),"S","ACC-CBL","ACC-MAN","","实物为宽口径款，非防胀气款"),
 ("TH-20261117-01","RMA-2603","L2","SKU-WC-3001",3,dt("2026-11-17"),"A","ACC-MAN","","","清点实收 3 包，面单 2 包"),
 ("TH-20261117-01","RMA-2603","L3","SKU-FB-4001",1,dt("2026-11-17"),"C","","","","碗体裂纹，判定 C 级报废"),
 ("TH-20261117-01","RMA-2604","L1","SKU-DP-2001",1,dt("2026-11-17"),"A","ACC-MAN","","","清点实收 1 包，面单 2 包"),
 ("TH-20261117-01","RMA-2604","L2","SKU-WC-3001",1,dt("2026-11-17"),"S","ACC-MAN","","","清点相符"),
 ("TH-20261117-01","RMA-2604","L3","SKU-AP-5001",2,dt("2026-11-17"),"A","","","","未见说明书"),
 ("TH-20261117-01","RMA-2603","L9","SKU-WC-3001",2,dt("2026-11-17"),"A","ACC-MAN","","","随单未附退货授权单打印件"),
 ("TH-20261118-01","RMA-2605","L2","SKU-DP-2001",1,dt("2026-11-18"),"B","ACC-MAN","","","尿不湿渗漏测试不合格，判定 B 级"),
 ("TH-20261118-01","RMA-2605","L3","SKU-WC-3001",2,dt("2026-11-18"),"S","ACC-MAN","","","清点相符"),
 ("TH-20261118-01","RMA-2606","L1","SKU-SB-6001",1,dt("2026-11-18"),"A","ACC-CHG","ACC-CBL","","功能自检正常"),
 ("TH-20261118-01","RMA-2606","L2","SKU-FB-4001",1,dt("2026-11-18"),"S","ACC-SCOOP","ACC-MAN","","清点相符"),
 ("TH-20261118-01","RMA-2606","L3","SKU-BN-1002",2,dt("2026-11-18"),"A","ACC-CBL","ACC-MAN","","清点实收 2 只"),
 ("TH-20261119-01","RMA-2607","L1","SKU-AP-5001",1,dt("2026-11-19"),"B","ACC-MAN","","","毛巾起球，判定 B 级"),
 ("TH-20261119-01","RMA-2607","L2","SKU-WC-3001",3,dt("2026-11-19"),"A","ACC-MAN","","","清点相符"),
 ("TH-20261119-01","RMA-2607","L3","SKU-DP-2002",1,dt("2026-11-19"),"C","ACC-MAN","","","包装内无尿片，判定 C 级"),
 ("TH-20261119-01","RMA-2608","L1","SKU-WC-3001",2,dt("2026-11-19"),"A","ACC-MAN","","","实物为湿巾整箱，非奶瓶"),
 ("TH-20261119-01","RMA-2608","L2","SKU-DP-2001",1,dt("2026-11-19"),"C","","","","尿片霉斑，判定 C 级报废"),
 ("TH-20261119-01","RMA-2608","L3","SKU-FB-4001",1,dt("2026-11-19"),"A","ACC-SCOOP","ACC-MAN","","随附量勺与说明书"),
 ("TH-20261119-01","RMA-2611","L1","SKU-AP-5001",1,dt("2026-11-19"),"S","ACC-MAN","","","面单 RMA 号 2611"),
 ("TH-20261120-01","RMA-2609","L1","SKU-WC-3001",2,dt("2026-11-20"),"A","ACC-MAN","","","包装受潮，降 A 级"),
 ("TH-20261120-01","RMA-2609","L2","SKU-AP-5001",1,dt("2026-11-20"),"A","ACC-MAN","","","清点实收 1 条，面单 2 条"),
 ("TH-20261120-01","RMA-2609","L3","SKU-SB-6001",2,dt("2026-11-20"),"S","ACC-CHG","ACC-CBL","","清点实收 2 台，面单 1 台"),
 ("TH-20261120-01","RMA-2610","L1","SKU-DP-2002",1,dt("2026-11-20"),"B","ACC-MAN","","","边缘脱胶，判定 B 级"),
 ("TH-20261120-01","RMA-2610","L2","SKU-BN-1002",1,dt("2026-11-20"),"S","ACC-CBL","ACC-MAN","","清点相符"),
 ("TH-20261120-01","RMA-2610","L3","SKU-WC-3001",1,dt("2026-11-20"),"S","","","","未见说明书"),
 ("TH-20261120-01","RMA-2699","L1","SKU-SB-6001",1,dt("2026-11-20"),"A","ACC-CHG","ACC-CBL","","面单 RMA 号 2699"),
]
BATCHES = [
 ("TH-20261116-01",dt("2026-11-16"),6,"东区退货暂存位 A-01"),
 ("TH-20261117-01",dt("2026-11-17"),7,"东区退货暂存位 A-02"),
 ("TH-20261118-01",dt("2026-11-18"),5,"东区退货暂存位 A-03"),
 ("TH-20261119-01",dt("2026-11-19"),7,"东区退货暂存位 A-04"),
 ("TH-20261120-01",dt("2026-11-20"),7,"东区退货暂存位 A-05"),
]

# ---------- 处理建议规则 ----------
SUGGEST_OWNER = {
 "退回发货方核实":"逆向物流专员","报废处理":"退货仓库主管","整行未收挂账":"退货仓库主管",
 "残品折价入库":"逆向履约专员","降级折价入库":"逆向履约专员","少收挂账":"退货仓库主管",
 "多收待确认":"退货仓库主管","补收配件":"客服售后专员","正常入库":"逆向履约专员",
}
SUGGEST_SLA = {
 "退回发货方核实":5,"报废处理":2,"整行未收挂账":3,"残品折价入库":1,"降级折价入库":1,
 "少收挂账":5,"多收待确认":5,"补收配件":7,"正常入库":1,
}
MAJOR_SUGGEST = {"退回发货方核实","报废处理","整行未收挂账"}
SUGGEST_ORDER = ["正常入库","少收挂账","多收待确认","补收配件","残品折价入库","降级折价入库","报废处理","退回发货方核实","整行未收挂账"]
RESULT_ORDER = ["差异重大","差异处理","无差异"]

# ---------- 行级实算 ----------
REC_MAP = {(r[1], r[2]): r for r in RECEIVED}
def acc_join(a1, a2, a3): return "|".join(x or "" for x in (a1, a2, a3))
def acc_set(*slots): return {a for a in slots if a}

LINES = []
for idx, e in enumerate(EXPECTED):
    rma, line, sku, qty, egrade, ea1, ea2, ea3 = e
    order, buyer, reason = RMAS[rma]
    eprice = SKU_PRICE[sku]
    rec = REC_MAP.get((rma, line))
    if rec:
        _b, _r, _l, rsku, rqty, rdate, rgrade, ra1, ra2, ra3, remark = rec
        P, O, Q = rqty, rsku, rgrade
        racc = acc_set(ra1, ra2, ra3)
        rconcat = acc_join(ra1, ra2, ra3)
        rprice = SKU_PRICE.get(rsku, D("0"))
        rrate = GRADE_RATE.get(rgrade, D("0"))
    else:
        P, O, Q, racc, rconcat, rprice, rrate, remark = 0, "", "", set(), "", D("0"), D("0"), ""
    erate = GRADE_RATE[egrade]
    eacc = [a for a in (ea1, ea2, ea3) if a]
    u = P - qty
    v = money(D(u) * eprice)
    w = 1 if (O != "" and O != sku) else 0
    # 配件比对以预期 SKU 清单为准；SKU 不符行实物整体存疑，不再判配件差异（并入退回处理）
    missing = [a for a in eacc if a not in racc] if (P > 0 and w == 0) else []
    x = money(D(qty) * (eprice - rprice)) if w else D("0.00")
    y, z = erate, rrate
    aa = 1 if (P > 0 and z < y) else 0
    ab = money(D(P) * rprice * (y - z)) if aa else D("0.00")
    ac = len(missing)
    ad = money(sum((ACC_PRICE[a] for a in missing), D("0"))) if P > 0 else D("0.00")
    ae = money(v + x + ab + ad)
    af = 1 if (u != 0 or w or aa or ac > 0) else 0
    # 差异类型文本（与公式同序：SKU不符、数量少收/多收、等级降级、配件缺失）
    parts = []
    if w: parts.append("SKU不符")
    if u < 0: parts.append("数量少收")
    elif u > 0: parts.append("数量多收")
    if aa: parts.append("等级降级")
    if ac > 0: parts.append("配件缺失")
    ag = "、".join(parts) if parts else "无差异"
    # 处理建议优先级：整行未收→SKU不符→C级→B级→少收→多收→配件缺失→等级降级→正常入库
    if P == 0: ah = "整行未收挂账"
    elif w: ah = "退回发货方核实"
    elif Q == "C": ah = "报废处理"
    elif Q == "B": ah = "残品折价入库"
    elif u < 0: ah = "少收挂账"
    elif u > 0: ah = "多收待确认"
    elif ac > 0: ah = "补收配件"
    elif aa: ah = "降级折价入库"
    else: ah = "正常入库"
    ai = 1 if ah in MAJOR_SUGGEST else 0
    LINES.append(dict(idx=idx, row=idx + 4, rma=rma, line=line, order=order, buyer=buyer,
                      reason=reason, sku=sku, qty=qty, egrade=egrade, ea1=ea1, ea2=ea2, ea3=ea3,
                      eprice=eprice, erate=erate, rec=rec, P=P, O=O, Q=Q, racc=racc,
                      rconcat=rconcat, rprice=rprice, rrate=rrate, remark=remark,
                      missing=missing, u=u, v=v, w=w, x=x, y=y, z=z, aa=aa, ab=ab, ac=ac,
                      ad=ad, ae=ae, af=af, ag=ag, ah=ah, ai=ai))

# ---------- 未授权收货行 ----------
UNAUTH = []
for r in RECEIVED:
    key = (r[1], r[2])
    if key not in {(e[0], e[1]) for e in EXPECTED}:
        UNAUTH.append(r)
assert len(UNAUTH) == 3

def unauth_concl(r):
    rma = r[1]
    if rma not in RMAS and rma not in LC_STATUS: return "无RMA授权记录"
    if LC_STATUS.get(rma) == "已取消": return "RMA已取消仍收货"
    return "RMA有效但超授权行"
UNAUTH_CONCL = { (r[1],r[2]): unauth_concl(r) for r in UNAUTH }

# ---------- 汇总与断言 ----------
EXPECTED_SET = {(e[0], e[1]) for e in EXPECTED}
assert len(EXPECTED) == 30 and len(RECEIVED) == 32 and len(RMAS) == 10 and len(LIFECYCLE) == 11
assert len(UNAUTH) == 3

DIFF_LINES = [l for l in LINES if l["af"] == 1]
CLEAN_LINES = [l for l in LINES if l["af"] == 0]
assert len(DIFF_LINES) == 18 and len(CLEAN_LINES) == 12
CNT = Counter(l["ah"] for l in LINES)
assert CNT == Counter({"正常入库":12,"少收挂账":3,"多收待确认":2,"补收配件":2,"残品折价入库":4,
                       "降级折价入库":1,"报废处理":3,"退回发货方核实":2,"整行未收挂账":1})
MAJOR_LINES = [l for l in LINES if l["ai"] == 1]
assert len(MAJOR_LINES) == 6
DIM = dict(
 sku_diff=sum(l["w"] for l in LINES),
 qty_diff=sum(1 for l in LINES if l["u"] != 0),
 qty_short=sum(1 for l in LINES if l["u"] < 0),
 qty_over=sum(1 for l in LINES if l["u"] > 0),
 grade_diff=sum(l["aa"] for l in LINES),
 acc_lines=sum(1 for l in LINES if l["ac"] > 0),
 acc_pcs=sum(l["ac"] for l in LINES),
)
assert DIM == dict(sku_diff=2, qty_diff=6, qty_short=4, qty_over=2, grade_diff=9, acc_lines=5, acc_pcs=6)

AMT = dict(
 qty=sum((l["v"] for l in LINES), D("0")),
 sku=sum((l["x"] for l in LINES), D("0")),
 grade=sum((l["ab"] for l in LINES), D("0")),
 acc=sum((l["ad"] for l in LINES), D("0")),
 total=sum((l["ae"] for l in LINES), D("0")),
)
assert AMT["qty"] == D("-68.00") and AMT["sku"] == D("50.00") and AMT["grade"] == D("534.40")
assert AMT["acc"] == D("47.00") and AMT["total"] == D("563.40")
assert AMT["qty"] + AMT["sku"] + AMT["grade"] + AMT["acc"] == AMT["total"]

UNAUTH_AMT = {}
for r in UNAUTH:
    rsku, rqty = r[3], r[4]
    UNAUTH_AMT[(r[1], r[2])] = money(D(rqty) * SKU_PRICE[rsku])
UNAUTH_TOTAL = money(sum(UNAUTH_AMT.values(), D("0")))
assert UNAUTH_TOTAL == D("366.00")
GRAND_TOTAL = money(AMT["total"] + UNAUTH_TOTAL)
assert GRAND_TOTAL == D("929.40")
UNAUTH_CONCL_CNT = Counter(UNAUTH_CONCL.values())
assert UNAUTH_CONCL_CNT == Counter({"RMA有效但超授权行":1,"RMA已取消仍收货":1,"无RMA授权记录":1})

# RMA 级汇总
RMA_STATS = {}
for rma in RMAS:
    ls = [l for l in LINES if l["rma"] == rma]
    unauth_rows = [r for r in UNAUTH if r[1] == rma]
    diff_n = sum(l["af"] for l in ls)
    major_n = sum(l["ai"] for l in ls)
    amt = money(sum((l["ae"] for l in ls), D("0")))
    uamt = money(sum((UNAUTH_AMT[(r[1], r[2])] for r in unauth_rows), D("0")))
    result = "差异重大" if (unauth_rows or major_n > 0) else ("差异处理" if diff_n > 0 else "无差异")
    RMA_STATS[rma] = dict(lines=ls, diff_n=diff_n, major_n=major_n, amt=amt, uamt=uamt,
                          unauth_n=len(unauth_rows), result=result,
                          exp_qty=sum(l["qty"] for l in ls), exp_val=money(sum((D(l["qty"])*l["eprice"] for l in ls),D("0"))),
                          rec_qty=sum(l["P"] for l in ls), rec_val=money(sum((D(l["P"])*l["rprice"] for l in ls),D("0"))))
RCNT = Counter(v["result"] for v in RMA_STATS.values())
assert RCNT == Counter({"差异重大":4,"差异处理":5,"无差异":1})
assert {r: v["result"] for r, v in RMA_STATS.items()} == {
 "RMA-2601":"差异处理","RMA-2602":"差异处理","RMA-2603":"差异重大","RMA-2604":"差异处理",
 "RMA-2605":"差异重大","RMA-2606":"无差异","RMA-2607":"差异重大","RMA-2608":"差异重大",
 "RMA-2609":"差异处理","RMA-2610":"差异处理"}

EXP_VAL_TOT = money(sum((v["exp_val"] for v in RMA_STATS.values()), D("0")))
REC_VAL_TOT = money(sum((v["rec_val"] for v in RMA_STATS.values()), D("0")))
assert EXP_VAL_TOT == D("3826.00") and REC_VAL_TOT == D("3708.00")
EXP_QTY_TOT = sum(v["exp_qty"] for v in RMA_STATS.values())
REC_QTY_TOT = sum(v["rec_qty"] for v in RMA_STATS.values())
assert (EXP_QTY_TOT, REC_QTY_TOT) == (44, 42)

# 实收等级分布（32 行）与预期等级分布（30 行）
REC_GRADE_CNT = Counter(r[6] for r in RECEIVED)
EXP_GRADE_CNT = Counter(e[4] for e in EXPECTED)
assert REC_GRADE_CNT == Counter({"S":11,"A":14,"B":4,"C":3})
assert EXP_GRADE_CNT == Counter({"S":17,"A":13})
BATCH_CNT = Counter(r[0] for r in RECEIVED)
assert BATCH_CNT == Counter({"TH-20261116-01":6,"TH-20261117-01":7,"TH-20261118-01":5,"TH-20261119-01":7,"TH-20261120-01":7})

# RMA 差异金额合计样本标准差（供统计表 _xlfn.STDEV.S 使用）
_lvals=[float(RMA_STATS[r]["amt"]) for r in RMAS]
_lmean=sum(_lvals)/len(_lvals)
RMA_AMT_STDEV=(sum((v-_lmean)**2 for v in _lvals)/(len(_lvals)-1))**0.5

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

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
def _match_criteria(value, criteria):
    """Excel COUNTIF/SUMIF 判据匹配：支持 = <> > >= < <= 前缀与纯文本相等。"""
    if isinstance(criteria,str):
        m = re.match(r'^(<=|>=|<>|=|>|<)\s*(.*)$',criteria)
        if m:
            op,rest = m.group(1),m.group(2)
            try:
                vn,cn = float(value),float(rest)
                return {'=':vn==cn,'<>':vn!=cn,'>':vn>cn,'>=':vn>=cn,'<':vn<cn,'<=':vn<=cn}[op]
            except (TypeError,ValueError):
                vs = "" if value is None else str(value)
                if op=='=': return vs==rest
                if op=='<>': return vs!=rest
                return False
        if isinstance(value,str): return value.lower()==criteria.lower()
        if isinstance(value,(int,float)) and not isinstance(value,bool):
            try: return abs(float(value)-float(criteria))<1e-9
            except ValueError: return False
        return value==criteria
    if isinstance(value,bool) or isinstance(criteria,bool): return value==criteria
    if isinstance(value,(int,float)) and isinstance(criteria,(int,float)): return value==criteria
    return value==criteria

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
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if _match_criteria(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(_match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if _match_criteria(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(_match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def xsearch(find,within):
    f = excel_text(find); w = excel_text(within)
    if f == "" or w == "": return None
    i = w.lower().find(f.lower())
    return i+1 if i >= 0 else None
def _literal_repr(value):
    if value is None: return '""'
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,str): return '"'+value.replace('"','""')+'"'
    if isinstance(value,float) and value.is_integer(): return str(int(value))
    return repr(value)
def extract_iferror(expr):
    """把 IFERROR(a,b) 提取为 __IE<n>__ 占位，返回 (expr, [(token,a,b)])；支持嵌套与字符串内括号。"""
    res=[]; i=0
    while True:
        j=expr.find('IFERROR(',i)
        if j<0: break
        if j>0 and (expr[j-1].isalnum() or expr[j-1]=='_'): i=j+1; continue
        k=j+8; depth=0; in_str=False; arg_start=k; args=[]; p=k
        while p<len(expr):
            ch=expr[p]
            if in_str:
                if ch=='"':
                    if p+1<len(expr) and expr[p+1]=='"': p+=2; continue
                    in_str=False
            else:
                if ch=='"': in_str=True
                elif ch=='(': depth+=1
                elif ch==')':
                    if depth==0:
                        args.append(expr[arg_start:p]); break
                    depth-=1
                elif ch==',' and depth==0:
                    args.append(expr[arg_start:p]); arg_start=p+1
            p+=1
        if len(args)<2: break
        token=f'__IE{len(res)}__'
        res.append((token,args[0],args[1]))
        expr=expr[:j]+token+expr[p+1:]
        i=j+len(token)
    return expr,res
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
    expr,ies=extract_iferror(expr)
    for token,inner,fallback in ies:
        try:
            val=eval_excel_expr(inner,wb,cache,stack,current_sheet)
        except Exception:
            try: val=eval_excel_expr(fallback,wb,cache,stack,current_sheet)
            except Exception: val=""
        expr=expr.replace(token,_literal_repr(val))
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
    expr=expr.replace('&','+')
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'NOT':lambda value:not value,
         'ROUND':xl_round,'SEARCH':xsearch,'ISNUMBER':lambda value:isinstance(value,(int,float)) and not isinstance(value,bool),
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
sheet_table(wb,"任务书与范围",f"{ENTITY} · 退货收货差异核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）退货仓"],["核验批次",BATCH],["收货区间",f"{RECV_START.isoformat()}至{RECV_END.isoformat()}"],["核验基准日",VERIFY_DATE.isoformat()],
 ["RMA 对象","10 张授权单、30 行预期明细；生命周期台账另含 1 张已取消单"],["实收行","32 行（含未授权收货 3 行）"],["输出","退货收货差异核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按 form_extra.json 索引核对"]],[26,112])
sheet_table(wb,"四维比对规则",f"{ENTITY} · RMA 预期 vs 实收四维比对规则",["维度","比对口径","差异判定"],[
 ["SKU","实收 SKU 与预期 SKU 逐字符比对","不一致即 SKU 不符"],
 ["数量","实收数量-预期数量，正数多收、负数少收","差值非 0 即数量差异；无实收行按全量少收"],
 ["等级","按残值率判定：实收残值率低于预期残值率即等级降级","降级即等级差异；升级不计差异"],
 ["配件","预期配件编码须出现在实收配件串中；SKU 不符行实物存疑，不再比对配件","缺失即配件差异；多收配件不计差异"],
 ["核对键","RMA 号|行号","实收行核对键在授权明细中不存在即未授权收货"]],[16,72,72])
sheet_table(wb,"差异金额口径",f"{ENTITY} · 差异金额测算口径",["项目","公式","说明"],[
 ["数量差异金额","(实收数量-预期数量)×预期 SKU 单价","正数多收、负数少收，按预期单价计量"],
 ["SKU 价差金额","预期数量×(预期单价-实收单价)","仅 SKU 不符行计列"],
 ["等级折价金额","实收数量×实收单价×(预期残值率-实收残值率)","仅等级降级行计列"],
 ["配件缺失金额","Σ 缺失配件单价","行级计价，不乘数量"],
 ["差异金额合计","数量差异金额+SKU价差金额+等级折价金额+配件缺失金额","授权明细行口径"],
 ["未授权收货金额","实收数量×实收单价","单独口径，不计入差异金额合计"]],[22,84,72])
sheet_table(wb,"分级与处理规则",f"{ENTITY} · 逆向质检分级与差异处理规则",["规则","口径"],[
 ["质检等级","S 全新可回架/ A 可售/ B 残品/ C 报废，残值率 1.00/0.90/0.60/0.00"],
 ["处理建议优先级","整行未收挂账→退回发货方核实→报废处理→残品折价入库→少收挂账→多收待确认→补收配件→降级折价入库→正常入库"],
 ["重大差异","处理建议为退回发货方核实、报废处理、整行未收挂账，或存在未授权收货行"],
 ["RMA 结论","任一重大差异→差异重大；有差异行→差异处理；否则无差异"],
 ["未授权核实","核对键不存在于授权明细即未授权；再按生命周期区分无 RMA 记录/已取消/有效但超授权"]],[18,116])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["行数","预期 30 行、实收 32 行","授权 29+未授权 3=32"],["差异行","四维任一差异即计 1 行","差异行+无差异行=30"],
 ["金额","分项求和=差异金额合计","勾稽差=0.00"],["占比","差异行/预期行、结论/10 单","0.000000%"],
 ["精度","金额 Decimal+ROUND_HALF_UP 2 位","百分比 6 位小数"]],[18,72,72])
wb.save(os.path.join(ATT,"附件01_退货核验任务书与差异规则.xlsx"))

# 附件02 SKU 与配件价目
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU主数据",f"{ENTITY} · SKU 主数据",["SKU","品名","类目","销售单价(元)"],
 [[s,n,c,float(D(p))] for s,n,c,p in SKU_ROWS],[14,34,12,14],{4:NUM2})
sheet_table(wb,"配件价目",f"{ENTITY} · 随附配件价目",["配件编码","配件名称","单价(元)","适用说明"],
 [[c,n,float(D(p)),u] for c,n,p,u in ACC_ROWS],[14,16,12,20],{3:NUM2})
sheet_table(wb,"等级参数",f"{ENTITY} · 逆向质检等级参数",["等级","级别名称","残值率","处置口径"],
 [[g,n,float(GRADE_RATE[g]),d] for g,n,r,d in GRADE_ROWS],[8,16,12,24],{3:PCT6})
wb.save(os.path.join(ATT,"附件02_SKU与配件价目.xlsx"))

# 附件03 RMA 授权明细
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"RMA授权明细",f"{ENTITY} · RMA 授权明细（预期）",["RMA号","行号","原订单号","买家","退货原因","预期SKU","预期数量","预期等级","配件1","配件2","配件3"],
 [[rma,line,RMAS[rma][0],RMAS[rma][1],RMAS[rma][2],sku,qty,eg,a1 or None,a2 or None,a3 or None] for rma,line,sku,qty,eg,a1,a2,a3 in EXPECTED],
 [12,8,14,14,14,14,10,10,12,12,12],{7:INT},
 ["每行一个预期 SKU；配件为空表示该 SKU 本行无此配件要求。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 授权明细字段口径",["字段","说明"],[
 ["行号","RMA 内序号 L1/L2/L3，与实收行核对键 RMA号|行号 对应"],["预期等级","RMA 授权时声明的商品状态等级，按附件02等级参数判定"],
 ["配件","预期随附配件编码清单，最多 3 项；实收配件缺失按行级计价"],["数量","授权退货数量，实收多退/少退均形成数量差异"]],[16,100])
wb.save(os.path.join(ATT,"附件03_RMA授权明细.xlsx"))

# 附件04 实收质检明细
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"实收质检明细",f"{ENTITY} · 实收质检明细",["收货批次","RMA号","行号","实收SKU","实收数量","实收日期","实收等级","配件1","配件2","配件3","QC备注"],
 [[b,rma,line,sku,qty,rdate,rg,a1 or None,a2 or None,a3 or None,remark] for b,rma,line,sku,qty,rdate,rg,a1,a2,a3,remark in RECEIVED],
 [16,12,8,14,10,12,10,12,12,12,52],{5:INT,6:"yyyy-mm-dd"},
 ["实收行可能不对应任何授权明细（未授权收货），须按核对键回查附件03。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 实收明细字段口径",["字段","说明"],[
 ["实收等级","仓库逆向质检判定等级 S/A/B/C，见附件02等级参数"],["配件","实收随附配件编码；多收配件不计差异"],
 ["QC备注","质检与清点事实记录，不含差异结论"]],[16,100])
wb.save(os.path.join(ATT,"附件04_实收质检明细.xlsx"))

# 附件05 生命周期与核实口径
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"RMA生命周期台账",f"{ENTITY} · RMA 生命周期台账",["RMA号","状态","申请日期","授权日期","签收日期","备注"],
 [[r,s,a1,a2,a3,n] for r,s,a1,a2,a3,n in LIFECYCLE],[12,14,12,12,12,48],{3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:"yyyy-mm-dd"},
 ["RMA-2611 已取消：客户撤销退货，无授权明细；RMA-2699 不在本台账。"])
sheet_table(wb,"收货批次台账",f"{ENTITY} · 收货批次台账",["批次号","收货日期","实收行数","暂存位"],
 [[b,d,n,p] for b,d,n,p in BATCHES],[16,12,12,24],{2:"yyyy-mm-dd",3:INT},
 ["批次行数合计应等于实收质检明细行数。"])
sheet_table(wb,"核实口径",f"{ENTITY} · 未授权收货与差异核实口径",["项目","口径"],[
 ["未授权判定","实收行核对键（RMA号|行号）在附件03授权明细中不存在即未授权"],
 ["未授权分类","RMA 号不在生命周期台账→无 RMA 授权记录；状态已取消→RMA 已取消仍收货；否则→RMA 有效但超授权行"],
 ["未授权处置","一律暂扣核实，确认授权或退回发货方后再行入库"],
 ["差异处理","按附件01处理建议优先级逐行给出处置；重大差异行优先处理"]],[18,100])
wb.save(os.path.join(ATT,"附件05_RMA生命周期与核实口径.xlsx"))

# ================= deliverable =================
# sheet order: 核验结论总览 / RMA收货总览 / 明细四维比对 / 实收核验与未授权 / 差异处理队列 / 差异统计与勾稽 / 核验说明
MINGXI, SHISHOU, ZONGLAN, DUILIE, JUIZHI, SHUOMING = "明细四维比对","实收核验与未授权","RMA收货总览","差异处理队列","差异统计与勾稽","核验说明"
SKU_RANGE, ACC_RANGE, GRADE_RANGE = "'核验说明'!$A$16:$D$23", "'核验说明'!$A$27:$D$31", "'核验说明'!$A$35:$D$38"
LC_RANGE = "'核验说明'!$A$42:$F$52"
SH_RANGE = f"'{SHISHOU}'!$D$4:$L$35"
MX_A, MX_AD = f"'{MINGXI}'!$A$4:$A$33", f"'{MINGXI}'!$AF$4:$AF$33"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · {BATCH}退货收货差异核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"核验批次",BATCH,None),(4,"收货区间",f"{RECV_START.isoformat()}至{RECV_END.isoformat()}",None),
 (5,"核验基准日",VERIFY_DATE,"yyyy-mm-dd"),(6,"RMA 核验对象",10,INT),(7,"预期明细行数",30,INT),
 (8,"实收核验行数",32,INT),(9,"未授权收货行数",3,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ("RMA 核验单数",f"=COUNTA('{ZONGLAN}'!$A$4:$A$13)",10,INT,"10 张授权单全覆盖"),
 ("预期明细行数",f"=COUNTA('{MINGXI}'!$A$4:$A$33)",30,INT,"30 行预期 SKU"),
 ("实收核验行数",f"=COUNTA('{SHISHOU}'!$A$4:$A$35)",32,INT,"含未授权 3 行"),
 ("已授权实收行",f"=COUNTIF('{SHISHOU}'!$O$4:$O$35,\"已授权\")",29,INT,"核对键命中授权明细"),
 ("未授权收货行",f"=COUNTIF('{SHISHOU}'!$O$4:$O$35,\"未授权\")",3,INT,"核对键未命中"),
 ("四维差异行数",f"=SUM('{MINGXI}'!$AF$4:$AF$33)",18,INT,"SKU/数量/等级/配件任一差异"),
 ("差异行占比",f"=B17/B13",18/30,PCT6,"差异行/预期明细行"),
 ("差异金额合计（授权行）",f"=SUM('{MINGXI}'!$AE$4:$AE$33)",float(AMT["total"]),NUM2,"四项分项合计"),
 ("未授权收货货值",f"=SUM('{SHISHOU}'!$P$4:$P$35)",float(UNAUTH_TOTAL),NUM2,"实收数量×实收单价"),
 ("全量差异口径",f"=B19+B20",float(GRAND_TOTAL),NUM2,"授权差异+未授权货值"),
 ("RMA 差异重大",f"=COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"差异重大\")",RCNT["差异重大"],INT,"重大差异或未授权"),
 ("RMA 差异处理",f"=COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"差异处理\")",RCNT["差异处理"],INT,"有差异行无重大项"),
 ("RMA 无差异",f"=COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"无差异\")",RCNT["无差异"],INT,"全部行正常入库"),
]
for i,(name,f,ev,fmt,note) in enumerate(overview,12):
    put(ws,i,1,name); put(ws,i,2,(f,ev),fmt=fmt); put(ws,i,3,note)
autowidth(ws,[30,16,56]); wrap_all(ws,1)

# RMA 收货总览
ws=wb.create_sheet(ZONGLAN)
zh=["RMA号","原订单号","买家","退货原因","RMA状态","预期行数","预期数量","预期货值","实收数量","实收货值","差异行数","差异金额合计","未授权行数","未授权货值","RMA结论"]
ws.cell(1,1,f"{ENTITY} · 10 张 RMA 收货总览").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(zh))
for j,h in enumerate(zh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,(rma,st) in enumerate(RMAS.items()):
    row=idx+4; s=RMA_STATS[rma]
    vals=[rma,st[0],st[1],st[2],
      (f"=IFERROR(VLOOKUP(A{row},{LC_RANGE},2,0),\"\")",LC_STATUS[rma]),
      (f"=COUNTIF('{MINGXI}'!$A$4:$A$33,A{row})",len(s["lines"])),
      (f"=SUMIF('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$H$4:$H$33)",s["exp_qty"]),
      (f"=SUMIF('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$N$4:$N$33)",float(s["exp_val"])),
      (f"=SUMIF('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$P$4:$P$33)",s["rec_qty"]),
      (f"=SUMIF('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$T$4:$T$33)",float(s["rec_val"])),
      (f"=COUNTIFS('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$AF$4:$AF$33,1)",s["diff_n"]),
      (f"=SUMIF('{MINGXI}'!$A$4:$A$33,A{row},'{MINGXI}'!$AE$4:$AE$33)",float(s["amt"])),
      (f"=COUNTIFS('{SHISHOU}'!$B$4:$B$35,A{row},'{SHISHOU}'!$O$4:$O$35,\"未授权\")",s["unauth_n"]),
      (f"=SUMIFS('{SHISHOU}'!$P$4:$P$35,'{SHISHOU}'!$B$4:$B$35,A{row},'{SHISHOU}'!$O$4:$O$35,\"未授权\")",float(s["uamt"])),
      (f"=IF(OR(M{row}>0,SUMIFS('{MINGXI}'!$AI$4:$AI$33,'{MINGXI}'!$A$4:$A$33,A{row})>0),\"差异重大\",IF(K{row}>0,\"差异处理\",\"无差异\"))",s["result"])]
    fmts={6:INT,7:INT,8:NUM2,9:INT,10:NUM2,11:INT,12:NUM2,13:INT,14:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,15,1,"合计",bold=True)
for col,f,ev,fmt in [(6,f"=SUM(F4:F13)",30,INT),(7,f"=SUM(G4:G13)",EXP_QTY_TOT,INT),
                     (8,f"=SUM(H4:H13)",float(EXP_VAL_TOT),NUM2),(9,f"=SUM(I4:I13)",REC_QTY_TOT,INT),
                     (10,f"=SUM(J4:J13)",float(REC_VAL_TOT),NUM2),(11,f"=SUM(K4:K13)",18,INT),
                     (12,f"=SUM(L4:L13)",float(AMT["total"]),NUM2),(13,f"=SUM(M4:M13)",1,INT),
                     (14,f"=SUM(N4:N13)",float(UNAUTH_AMT[("RMA-2603","L9")]),NUM2)]:
    put(ws,15,col,(f,ev),fmt=fmt,bold=True)
autowidth(ws,[12,12,12,12,12,10,10,12,10,12,10,12,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 明细四维比对
ws=wb.create_sheet(MINGXI)
mh=["RMA号","行号","核对键","原订单号","买家","退货原因","预期SKU","预期数量","预期等级","配件1","配件2","配件3","预期单价","预期货值","实收SKU","实收数量","实收等级","实收配件串","实收单价","实收货值","数量差异","数量差异金额","SKU不符","SKU价差金额","预期残值率","实收残值率","等级差异","等级折价金额","配件缺失数","配件缺失金额","差异金额合计","差异标记","差异类型","处理建议","重大差异"]
ws.cell(1,1,f"{ENTITY} · 30 行预期明细四维比对").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=46
for l in LINES:
    r=l["row"]
    rec=l["rec"]
    vals=[l["rma"],l["line"],
      (f'=A{r}&"|"&B{r}',f"{l['rma']}|{l['line']}"),
      l["order"],l["buyer"],l["reason"],l["sku"],l["qty"],l["egrade"],l["ea1"] or None,l["ea2"] or None,l["ea3"] or None,
      (f"=IFERROR(VLOOKUP(G{r},{SKU_RANGE},4,0),0)",float(l["eprice"])),
      (f"=H{r}*M{r}",float(D(l["qty"])*l["eprice"])),
      (f"=IFERROR(VLOOKUP(C{r},{SH_RANGE},2,0),\"\")",l["O"]),
      (f"=IFERROR(VLOOKUP(C{r},{SH_RANGE},3,0),0)",l["P"]),
      (f"=IFERROR(VLOOKUP(C{r},{SH_RANGE},5,0),\"\")",l["Q"]),
      (f"=IFERROR(VLOOKUP(C{r},{SH_RANGE},9,0),\"\")",l["rconcat"]),
      (f"=IFERROR(VLOOKUP(O{r},{SKU_RANGE},4,0),0)",float(l["rprice"])),
      (f"=P{r}*S{r}",float(D(l["P"])*l["rprice"])),
      (f"=P{r}-H{r}",l["u"]),
      (f"=U{r}*M{r}",float(l["v"])),
      (f'=IF(AND(O{r}<>"",O{r}<>G{r}),1,0)',l["w"]),
      (f"=IF(W{r}=1,ROUND(H{r}*(M{r}-S{r}),2),0)",float(l["x"])),
      (f"=IFERROR(VLOOKUP(I{r},{GRADE_RANGE},3,0),0)",float(l["y"])),
      (f"=IFERROR(VLOOKUP(Q{r},{GRADE_RANGE},3,0),0)",float(l["z"])),
      (f"=IF(AND(P{r}>0,Z{r}<Y{r}),1,0)",l["aa"]),
      (f"=IF(AA{r}=1,ROUND(P{r}*S{r}*(Y{r}-Z{r}),2),0)",float(l["ab"])),
      (f"=IF(AND(P{r}>0,W{r}=0),(IF(AND(LEN(J{r})>0,NOT(ISNUMBER(SEARCH(J{r},R{r})))),1,0)+IF(AND(LEN(K{r})>0,NOT(ISNUMBER(SEARCH(K{r},R{r})))),1,0)+IF(AND(LEN(L{r})>0,NOT(ISNUMBER(SEARCH(L{r},R{r})))),1,0)),0)",l["ac"]),
      (f"=IF(AND(P{r}>0,W{r}=0),(IF(AND(LEN(J{r})>0,NOT(ISNUMBER(SEARCH(J{r},R{r})))),IFERROR(VLOOKUP(J{r},{ACC_RANGE},3,0),0),0)+IF(AND(LEN(K{r})>0,NOT(ISNUMBER(SEARCH(K{r},R{r})))),IFERROR(VLOOKUP(K{r},{ACC_RANGE},3,0),0),0)+IF(AND(LEN(L{r})>0,NOT(ISNUMBER(SEARCH(L{r},R{r})))),IFERROR(VLOOKUP(L{r},{ACC_RANGE},3,0),0),0)),0)",float(l["ad"])),
      (f"=ROUND(V{r}+X{r}+AB{r}+AD{r},2)",float(l["ae"])),
      (f"=IF(OR(U{r}<>0,W{r}=1,AA{r}=1,AC{r}>0),1,0)",l["af"]),
      (f'=IF(AF{r}=0,"无差异",IF(W{r}=1,"SKU不符","")&IF(AND(OR(U{r}<0,U{r}>0),W{r}=1),"、","")&IF(U{r}<0,"数量少收",IF(U{r}>0,"数量多收",""))&IF(AND(AA{r}=1,OR(W{r}=1,U{r}<>0)),"、","")&IF(AA{r}=1,"等级降级","")&IF(AND(AC{r}>0,OR(W{r}=1,U{r}<>0,AA{r}=1)),"、","")&IF(AC{r}>0,"配件缺失",""))',l["ag"]),
      (f'=IF(P{r}=0,"整行未收挂账",IF(W{r}=1,"退回发货方核实",IF(Q{r}="C","报废处理",IF(Q{r}="B","残品折价入库",IF(U{r}<0,"少收挂账",IF(U{r}>0,"多收待确认",IF(AC{r}>0,"补收配件",IF(AA{r}=1,"降级折价入库","正常入库"))))))))',l["ah"]),
      (f'=IF(OR(AH{r}="退回发货方核实",AH{r}="报废处理",AH{r}="整行未收挂账"),1,0)',l["ai"])]
    fmts={8:INT,13:NUM2,14:NUM2,16:INT,19:NUM2,20:NUM2,21:INT,22:NUM2,23:INT,24:NUM2,25:PCT6,26:PCT6,27:INT,28:NUM2,29:INT,30:NUM2,31:NUM2,32:INT,35:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,8,16,12,12,12,14,10,10,12,12,12,12,12,14,10,10,20,12,12,10,12,10,12,12,10,10,10,12,12,12,10,30,12,56,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 实收核验与未授权
ws=wb.create_sheet(SHISHOU)
sh=["收货批次","RMA号","行号","核对键","实收SKU","实收数量","实收日期","实收等级","配件1","配件2","配件3","配件串","实收单价","实收货值","授权核验","未授权金额","RMA状态","核实结论","处理建议"]
ws.cell(1,1,f"{ENTITY} · 32 行实收核验与未授权台账").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
EXPECTED_KEYS = {(e[0],e[1]) for e in EXPECTED}
for idx,r in enumerate(RECEIVED):
    row=idx+4; b,rma,line,rsku,rqty,rdate,rgrade,ra1,ra2,ra3,remark=r
    key=f"{rma}|{line}"
    authorized = (rma,line) in EXPECTED_KEYS
    rprice = SKU_PRICE[rsku]
    rstatus = LC_STATUS.get(rma,"")
    if authorized: concl, sug = "—","—"
    elif rma not in LC_STATUS: concl, sug = "无RMA授权记录","暂扣核实"
    elif rstatus == "已取消": concl, sug = "RMA已取消仍收货","暂扣核实"
    else: concl, sug = "RMA有效但超授权行","暂扣核实"
    vals=[b,rma,line,(f'=B{row}&"|"&C{row}',key),rsku,rqty,rdate,rgrade,ra1 or None,ra2 or None,ra3 or None,
      (f'=I{row}&"|"&J{row}&"|"&K{row}',acc_join(ra1,ra2,ra3)),
      (f"=IFERROR(VLOOKUP(E{row},{SKU_RANGE},4,0),0)",float(rprice)),
      (f"=F{row}*M{row}",float(D(rqty)*rprice)),
      (f'=IF(COUNTIF(\'{MINGXI}\'!$C$4:$C$33,D{row})>0,"已授权","未授权")',"已授权" if authorized else "未授权"),
      (f'=IF(O{row}="未授权",N{row},0)',float(D(rqty)*rprice) if not authorized else 0.0),
      (f"=IFERROR(VLOOKUP(B{row},{LC_RANGE},2,0),\"\")",rstatus),
      (f'=IF(O{row}="已授权","—",IF(Q{row}="","无RMA授权记录",IF(Q{row}="已取消","RMA已取消仍收货","RMA有效但超授权行")))',concl),
      (f'=IF(O{row}="已授权","—","暂扣核实")',sug)]
    fmts={6:INT,7:"yyyy-mm-dd",13:NUM2,14:NUM2,16:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,37,1,"未授权核验",bold=True); ws.merge_cells("A37:S37")
for j,h in enumerate(["核实结论","行数","货值合计","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
for i,(cname,cnt,amt,note) in enumerate([("RMA有效但超授权行",1,float(D("2")*SKU_PRICE["SKU-WC-3001"]),"RMA-2603 L9"),
                                        ("RMA已取消仍收货",1,float(D("1")*SKU_PRICE["SKU-AP-5001"]),"RMA-2611 L1"),
                                        ("无RMA授权记录",1,float(D("1")*SKU_PRICE["SKU-SB-6001"]),"RMA-2699 L1")],39):
    put(ws,i,1,cname); put(ws,i,2,(f'=COUNTIFS($O$4:$O$35,"未授权",$R$4:$R$35,A{i})',cnt),fmt=INT); put(ws,i,3,(f'=SUMIFS($P$4:$P$35,$O$4:$O$35,"未授权",$R$4:$R$35,A{i})',amt),fmt=NUM2); put(ws,i,4,note)
put(ws,42,1,"合计",bold=True); put(ws,42,2,("=SUM(B39:B41)",3),fmt=INT,bold=True); put(ws,42,3,("=SUM(C39:C41)",float(UNAUTH_TOTAL)),fmt=NUM2,bold=True); put(ws,42,4,"未授权货值合计",bold=True)
autowidth(ws,[16,12,8,16,14,10,12,10,12,12,12,20,12,12,10,12,12,22,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 差异处理队列（仅差异行，18 行）
ws=wb.create_sheet(DUILIE)
qh=["RMA号","行号","预期SKU","实收SKU","差异类型","差异金额","处理建议","责任岗位","SLA天数","处理时限","优先级","退货原因"]
ws.cell(1,1,f"{ENTITY} · 差异处理执行队列（{len(DIFF_LINES)} 行差异）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,l in enumerate(DIFF_LINES):
    row=i+4; src=l["row"]
    sug=l["ah"]
    vals=[
      (f"='{MINGXI}'!A{src}",l["rma"]),(f"='{MINGXI}'!B{src}",l["line"]),
      (f"='{MINGXI}'!G{src}",l["sku"]),(f"='{MINGXI}'!O{src}",l["O"] if l["O"] else ""),
      (f"='{MINGXI}'!AG{src}",l["ag"]),(f"='{MINGXI}'!AE{src}",float(l["ae"])),
      (f"='{MINGXI}'!AH{src}",sug),
      (f'=IF(G{row}="退回发货方核实","逆向物流专员",IF(G{row}="报废处理","退货仓库主管",IF(G{row}="整行未收挂账","退货仓库主管",IF(G{row}="残品折价入库","逆向履约专员",IF(G{row}="降级折价入库","逆向履约专员",IF(G{row}="少收挂账","退货仓库主管",IF(G{row}="多收待确认","退货仓库主管",IF(G{row}="补收配件","客服售后专员","逆向履约专员"))))))))',SUGGEST_OWNER[sug]),
      (f'=IF(G{row}="退回发货方核实",5,IF(G{row}="报废处理",2,IF(G{row}="整行未收挂账",3,IF(G{row}="残品折价入库",1,IF(G{row}="降级折价入库",1,IF(G{row}="少收挂账",5,IF(G{row}="多收待确认",5,IF(G{row}="补收配件",7,1))))))))',SUGGEST_SLA[sug]),
      (f"='核验结论总览'!$B$5+I{row}",to_excel(VERIFY_DATE+timedelta(days=SUGGEST_SLA[sug]))),
      (f"=IF('{MINGXI}'!AI{src}=1,1,2)",1 if l["ai"] else 2),
      (f"='{MINGXI}'!F{src}",l["reason"])]
    fmts={6:NUM2,9:INT,10:"yyyy-mm-dd",11:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
qend=3+len(DIFF_LINES)
put(ws,qend+1,1,"队列闭合",bold=True); ws.merge_cells(start_row=qend+1,start_column=1,end_row=qend+1,end_column=6)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,qend+2,j,h,bold=True,fill=HDR)
qchecks=[
 ("队列行数",f"=COUNTA(A4:A{qend})",len(DIFF_LINES),f"=SUM('{MINGXI}'!$AF$4:$AF$33)",18,"队列行=差异行"),
 ("队列金额",f"=SUM(F4:F{qend})",float(AMT["total"]),f"=SUM('{MINGXI}'!$AE$4:$AE$33)",float(AMT["total"]),"队列金额=授权差异合计"),
 ("重大差异行",f"=COUNTIF(K4:K{qend},1)",len(MAJOR_LINES),f"=SUM('{MINGXI}'!$AI$4:$AI$33)",len(MAJOR_LINES),"重大行两侧一致"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(qchecks,qend+3):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2 if "金额" in name else INT); put(ws,i,3,(rf,rv),fmt=NUM2 if "金额" in name else INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,8,14,14,30,12,16,14,10,12,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 差异统计与勾稽
ws=wb.create_sheet(JUIZHI)
ws.cell(1,1,f"{ENTITY} · 差异统计与勾稽校验").font=TF; ws.merge_cells("A1:F1")
put(ws,3,1,"四维差异统计",bold=True); ws.merge_cells("A3:D3")
for j,h in enumerate(["统计项","行数","占比","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
dim_rows=[
 ("SKU 不符行数",f"=COUNTIF('{MINGXI}'!$W$4:$W$33,1)",DIM["sku_diff"],"预期SKU与实收SKU不一致"),
 ("数量差异行数",f"=COUNTIF('{MINGXI}'!$U$4:$U$33,\"<>0\")",DIM["qty_diff"],"实收数量≠预期数量"),
 ("其中少收",f"=COUNTIF('{MINGXI}'!$U$4:$U$33,\"<0\")",DIM["qty_short"],"含整行未收 1 行"),
 ("其中多收",f"=COUNTIF('{MINGXI}'!$U$4:$U$33,\">0\")",DIM["qty_over"],"实收多于授权"),
 ("等级降级行数",f"=COUNTIF('{MINGXI}'!$AA$4:$AA$33,1)",DIM["grade_diff"],"实收残值率低于预期"),
 ("配件缺失行数",f"=COUNTIF('{MINGXI}'!$AC$4:$AC$33,\">0\")",DIM["acc_lines"],"预期配件未在实收出现"),
 ("配件缺失件数",f"=SUM('{MINGXI}'!$AC$4:$AC$33)",DIM["acc_pcs"],"缺失配件编码合计"),
 ("差异行数（并集）",f"=SUM('{MINGXI}'!$AF$4:$AF$33)",18,"四维任一差异即计 1 行"),
 ("无差异行数",f"=COUNTIF('{MINGXI}'!$AF$4:$AF$33,0)",12,"全部维度一致"),
]
for i,(name,f,ev,note) in enumerate(dim_rows,5):
    put(ws,i,1,name); put(ws,i,2,(f,ev),fmt=INT); put(ws,i,3,(f"=B{i}/30",ev/30),fmt=PCT6); put(ws,i,4,note); ws.merge_cells(start_row=i,start_column=4,end_row=i,end_column=6)
put(ws,15,1,"差异行占比校验",bold=True); put(ws,15,2,("=B12+B13",30),fmt=INT); put(ws,15,3,"差异行+无差异行=预期行",bold=True)

put(ws,17,1,"差异金额测算",bold=True); ws.merge_cells("A17:C17")
for j,h in enumerate(["金额项目","金额(元)","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
amt_rows=[
 ("数量差异金额合计",f"=SUM('{MINGXI}'!$V$4:$V$33)",float(AMT["qty"]),"(实收-预期)×预期单价"),
 ("SKU 价差金额合计",f"=SUM('{MINGXI}'!$X$4:$X$33)",float(AMT["sku"]),"仅 SKU 不符行"),
 ("等级折价金额合计",f"=SUM('{MINGXI}'!$AB$4:$AB$33)",float(AMT["grade"]),"仅等级降级行"),
 ("配件缺失金额合计",f"=SUM('{MINGXI}'!$AD$4:$AD$33)",float(AMT["acc"]),"行级计价"),
 ("差异金额合计（授权行）",f"=SUM('{MINGXI}'!$AE$4:$AE$33)",float(AMT["total"]),"四项分项合计"),
 ("未授权收货货值",f"=SUM('{SHISHOU}'!$P$4:$P$35)",float(UNAUTH_TOTAL),"单独口径"),
 ("全量差异口径",f"=B23+B24",float(GRAND_TOTAL),"授权差异+未授权货值"),
]
for i,(name,f,ev,note) in enumerate(amt_rows,19):
    put(ws,i,1,name); put(ws,i,2,(f,ev),fmt=NUM2); put(ws,i,3,note); ws.merge_cells(start_row=i,start_column=3,end_row=i,end_column=6)
put(ws,27,1,"RMA 差异金额合计样本标准差",bold=True); put(ws,27,2,(f"=_xlfn.STDEV.S('{ZONGLAN}'!$L$4:$L$13)",RMA_AMT_STDEV),fmt=NUM2); put(ws,27,3,"10 张 RMA 差异金额合计的样本标准差",bold=True); ws.merge_cells(start_row=27,start_column=3,end_row=27,end_column=6)

put(ws,29,1,"处理建议分布",bold=True); ws.merge_cells("A29:C29")
for j,h in enumerate(["处理建议","行数","占比"],1): put(ws,30,j,h,bold=True,fill=HDR)
for i,sug in enumerate(SUGGEST_ORDER,31):
    put(ws,i,1,sug); put(ws,i,2,(f"=COUNTIF('{MINGXI}'!$AH$4:$AH$33,A{i})",CNT[sug]),fmt=INT); put(ws,i,3,(f"=B{i}/30",CNT[sug]/30),fmt=PCT6)
put(ws,40,1,"合计",bold=True); put(ws,40,2,(f"=SUM(B31:B39)",30),fmt=INT,bold=True); put(ws,40,3,("=SUM(C31:C39)",1.0),fmt=PCT6,bold=True)

put(ws,42,1,"RMA 结论分布",bold=True); ws.merge_cells("A42:C42")
for j,h in enumerate(["RMA 结论","单数","占比"],1): put(ws,43,j,h,bold=True,fill=HDR)
for i,res in enumerate(RESULT_ORDER,44):
    put(ws,i,1,res); put(ws,i,2,(f"=COUNTIF('{ZONGLAN}'!$O$4:$O$13,A{i})",RCNT[res]),fmt=INT); put(ws,i,3,(f"=B{i}/10",RCNT[res]/10),fmt=PCT6)
put(ws,47,1,"合计",bold=True); put(ws,47,2,("=SUM(B44:B46)",10),fmt=INT,bold=True); put(ws,47,3,("=SUM(C44:C46)",1.0),fmt=PCT6,bold=True)

put(ws,49,1,"实收质检等级分布",bold=True); ws.merge_cells("A49:C49")
for j,h in enumerate(["实收等级","行数","占比"],1): put(ws,50,j,h,bold=True,fill=HDR)
for i,g in enumerate(["S","A","B","C"],51):
    put(ws,i,1,g); put(ws,i,2,(f"=COUNTIF('{SHISHOU}'!$H$4:$H$35,A{i})",REC_GRADE_CNT[g]),fmt=INT); put(ws,i,3,(f"=B{i}/32",REC_GRADE_CNT[g]/32),fmt=PCT6)
put(ws,55,1,"合计",bold=True); put(ws,55,2,("=SUM(B51:B54)",32),fmt=INT,bold=True); put(ws,55,3,("=SUM(C51:C54)",1.0),fmt=PCT6,bold=True)

put(ws,57,1,"闭合校验",bold=True); ws.merge_cells("A57:F57")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,58,j,h,bold=True,fill=HDR)
checks=[
 ("明细行数闭合",f"=COUNTA('{MINGXI}'!$A$4:$A$33)",30,f"=COUNTA('{MINGXI}'!$A$4:$A$33)",30,"30 行预期明细"),
 ("实收行数闭合",f"=COUNTA('{SHISHOU}'!$A$4:$A$35)",32,f"=COUNTA('{SHISHOU}'!$A$4:$A$35)",32,"32 行实收"),
 ("授权核验闭合",f'=COUNTIF(\'{SHISHOU}\'!$O$4:$O$35,"已授权")+COUNTIF(\'{SHISHOU}\'!$O$4:$O$35,"未授权")',32,f"=COUNTA('{SHISHOU}'!$A$4:$A$35)",32,"授权+未授权=实收行"),
 ("差异行闭合",f"=SUM('{MINGXI}'!$AF$4:$AF$33)+COUNTIF('{MINGXI}'!$AF$4:$AF$33,0)",30,f"=COUNTA('{MINGXI}'!$A$4:$A$33)",30,"差异+无差异=30"),
 ("数量差异分项",f"=COUNTIF('{MINGXI}'!$U$4:$U$33,\"<0\")+COUNTIF('{MINGXI}'!$U$4:$U$33,\">0\")",DIM["qty_diff"],f"=COUNTIF('{MINGXI}'!$U$4:$U$33,\"<>0\")",DIM["qty_diff"],"少收+多收=数量差异行"),
 ("金额分项闭合",f"=SUM('{MINGXI}'!$V$4:$V$33)+SUM('{MINGXI}'!$X$4:$X$33)+SUM('{MINGXI}'!$AB$4:$AB$33)+SUM('{MINGXI}'!$AD$4:$AD$33)",float(AMT["total"]),f"=SUM('{MINGXI}'!$AE$4:$AE$33)",float(AMT["total"]),"四项分项=差异金额合计"),
 ("RMA 结论闭合",f"=COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"差异重大\")+COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"差异处理\")+COUNTIF('{ZONGLAN}'!$O$4:$O$13,\"无差异\")",10,f"=COUNTA('{ZONGLAN}'!$A$4:$A$13)",10,"三类结论=10 单"),
 ("未授权货值闭合",f"=SUM('{SHISHOU}'!$P$4:$P$35)",float(UNAUTH_TOTAL),f"=SUMIFS('{SHISHOU}'!$N$4:$N$35,'{SHISHOU}'!$O$4:$O$35,\"未授权\")",float(UNAUTH_TOTAL),"未授权金额列=未授权货值"),
 ("预期货值勾稽",f"=SUM('{MINGXI}'!$N$4:$N$33)",float(EXP_VAL_TOT),f"=SUM('{ZONGLAN}'!$H$4:$H$13)",float(EXP_VAL_TOT),"明细合计=RMA 总览合计"),
 ("实收货值勾稽",f"=SUM('{MINGXI}'!$T$4:$T$33)",float(REC_VAL_TOT),f"=SUM('{ZONGLAN}'!$J$4:$J$13)",float(REC_VAL_TOT),"明细合计=RMA 总览合计"),
 ("队列行数闭合",f"=COUNTA('{DUILIE}'!$A$4:$A$21)",18,f"=SUM('{MINGXI}'!$AF$4:$AF$33)",18,"队列=差异行"),
 ("队列金额闭合",f"=SUM('{DUILIE}'!$F$4:$F$21)",float(AMT["total"]),f"=SUM('{MINGXI}'!$AE$4:$AE$33)",float(AMT["total"]),"队列金额=差异合计"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks,59):
    moneyish = "金额" in name or "货值" in name or "勾稽" in name
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2 if moneyish else INT); put(ws,i,3,(rf,rv),fmt=NUM2 if moneyish else INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0.0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[24,14,14,10,10,56]); wrap_all(ws,1)

# 核验说明（规则 + 快照；行位是公式引用契约）
ws=wb.create_sheet(SHUOMING)
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("比对口径","四维=SKU/数量/等级/配件；等级按残值率判定，实收残值率低于预期即等级降级，升级不计差异"),
 ("数量口径","数量差异=实收数量-预期数量，正数多收、负数少收；无实收行按全量少收"),
 ("配件口径","配件缺失=预期配件编码未出现在实收配件串；多收配件不计差异；SKU不符行不再比对配件；配件金额按行级计价不乘数量"),
 ("金额口径","数量差异金额+SKU价差金额+等级折价金额+配件缺失金额=差异金额合计；未授权收货金额单独口径"),
 ("未授权口径","实收核对键在授权明细中不存在即未授权；再按生命周期区分无 RMA 记录/已取消/有效但超授权"),
 ("处理建议优先级","整行未收挂账→退回发货方核实→报废处理→残品折价入库→少收挂账→多收待确认→补收配件→降级折价入库→正常入库"),
 ("RMA 结论","任一重大差异行（退回发货方核实/报废处理/整行未收挂账）或未授权行→差异重大；有差异行→差异处理；否则无差异"),
 ("精度","金额 Decimal+ROUND_HALF_UP 保留 2 位；百分比 0.000000%；所有勾稽差为 0"),
 ("平台能力选项数量/顺序以领取时为准","领题后按 form_extra.json 的索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b); ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=6)
ws.cell(14,1,"基础价目快照（附件02 SKU 主数据，只读镜像）").font=TF; ws.merge_cells("A14:F14")
for j,h in enumerate(["SKU","品名","类目","销售单价(元)"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,(s,n,c,p) in enumerate(SKU_ROWS):
    row=16+i
    for j,v in enumerate([s,n,c,float(D(p))],1): put(ws,row,j,v,fmt=NUM2 if j==4 else None)
ws.cell(25,1,"配件价目快照（附件02，只读镜像）").font=TF; ws.merge_cells("A25:F25")
for j,h in enumerate(["配件编码","配件名称","单价(元)","适用说明"],1): put(ws,26,j,h,bold=True,fill=HDR)
for i,(c,n,p,u) in enumerate(ACC_ROWS):
    row=27+i
    for j,v in enumerate([c,n,float(D(p)),u],1): put(ws,row,j,v,fmt=NUM2 if j==3 else None)
ws.cell(33,1,"等级参数快照（附件02，只读镜像）").font=TF; ws.merge_cells("A33:F33")
for j,h in enumerate(["等级","级别名称","残值率","处置口径"],1): put(ws,34,j,h,bold=True,fill=HDR)
for i,(g,n,r,d) in enumerate(GRADE_ROWS):
    row=35+i
    for j,v in enumerate([g,n,float(GRADE_RATE[g]),d],1): put(ws,row,j,v,fmt=PCT6 if j==3 else None)
ws.cell(40,1,"RMA 生命周期台账快照（附件05，只读镜像）").font=TF; ws.merge_cells("A40:F40")
for j,h in enumerate(["RMA号","RMA状态","申请日期","授权日期","签收日期","备注"],1): put(ws,41,j,h,bold=True,fill=HDR)
for i,(rma,st,a1,a2,a3,note) in enumerate(LIFECYCLE):
    row=42+i
    vals=[rma,st,a1,a2,a3,note]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j in (3,4,5) and v else None)
ws.cell(54,1,"RMA 授权明细快照（附件03，只读镜像）").font=TF; ws.merge_cells("A54:J54")
for j,h in enumerate(["RMA号","行号","原订单号","买家","退货原因","预期SKU","预期数量","预期等级","配件1","配件2","配件3"],1): put(ws,55,j,h,bold=True,fill=HDR)
for i,(rma,line,sku,qty,eg,a1,a2,a3) in enumerate(EXPECTED):
    row=56+i; order,buyer,reason=RMAS[rma]
    vals=[rma,line,order,buyer,reason,sku,qty,eg,a1 or None,a2 or None,a3 or None]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==7 else None)
autowidth(ws,[22,30,14,14,14,14,14,14,12,12,12,20]); wrap_all(ws,1)

# Save and independent readback validation.
name="退货收货差异核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
    if isinstance(exp,str):
        ok = (got == exp) or (exp=="" and got in (None,""))
    else:
        ok = got is not None and abs(float(got)-float(exp)) < 1e-8
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final decisions from read-back evidence fields.
detail=wv[MINGXI]
for l in LINES:
    row=l["row"]
    P=detail.cell(row,16).value or 0
    u=detail.cell(row,21).value or 0
    w=detail.cell(row,23).value or 0
    aa=detail.cell(row,27).value or 0
    ac=detail.cell(row,29).value or 0
    Q=detail.cell(row,17).value or ""
    exp_ah = "整行未收挂账" if P==0 else "退回发货方核实" if w else "报废处理" if Q=="C" else "残品折价入库" if Q=="B" else "少收挂账" if u<0 else "多收待确认" if u>0 else "补收配件" if ac>0 else "降级折价入库" if aa else "正常入库"
    assert exp_ah == detail.cell(row,34).value,(row,exp_ah,detail.cell(row,34).value)
zl=wv[ZONGLAN]
for idx,(rma,st) in enumerate(RMAS.items()):
    row=idx+4
    got=zl.cell(row,15).value
    assert got == RMA_STATS[rma]["result"],(rma,RMA_STATS[rma]["result"],got)
assert sum(wv[JUIZHI].cell(r,2).value for r in range(44,47)) == 10
assert all(wv[JUIZHI].cell(r,5).value == "通过" for r in range(59,71))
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
ids_text={s:"、".join(rma for rma,v in RMA_STATS.items() if v["result"]==s) for s in RESULT_ORDER}
TODAY=date.today().isoformat()
CLOSURE_DIFFS={
 "line_count":len(LINES)-30,
 "received_count":len(RECEIVED)-32,
 "auth_split":sum(1 for l in LINES if l["P"]>0)-29,
 "diff_closure":len(DIFF_LINES)+len(CLEAN_LINES)-30,
 "qty_split":DIM["qty_short"]+DIM["qty_over"]-DIM["qty_diff"],
 "amount_bridge":float(AMT["qty"]+AMT["sku"]+AMT["grade"]+AMT["acc"]-AMT["total"]),
 "grand_bridge":float(AMT["total"]+UNAUTH_TOTAL-GRAND_TOTAL),
 "result_count":sum(RCNT.values())-10,
 "suggestion_count":sum(CNT.values())-30,
 "grade_count":sum(REC_GRADE_CNT.values())-32,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "rma_total":len(RMAS),"expected_line_total":len(EXPECTED),"received_row_total":len(RECEIVED),
 "expected_qty_total":EXP_QTY_TOT,"expected_value_total":float(EXP_VAL_TOT),
 "received_qty_total":REC_QTY_TOT,"received_value_total":float(REC_VAL_TOT),
 "authorized_received_rows":29,"unauthorized_received_rows":3,
 "diff_line_total":len(DIFF_LINES),"clean_line_total":len(CLEAN_LINES),"diff_line_pct6":pct6(D(len(DIFF_LINES))/D(30)),
 "dimension_counts":{k:DIM[k] for k in ("sku_diff","qty_diff","qty_short","qty_over","grade_diff","acc_lines","acc_pcs")},
 "amount_qty_total":float(AMT["qty"]),"amount_sku_total":float(AMT["sku"]),"amount_grade_total":float(AMT["grade"]),
 "amount_acc_total":float(AMT["acc"]),"amount_diff_total":float(AMT["total"]),
 "unauthorized_amount_total":float(UNAUTH_TOTAL),"grand_total":float(GRAND_TOTAL),
 "result_counts":{s:RCNT[s] for s in RESULT_ORDER},"result_ids":{s:[k for k,v in RMA_STATS.items() if v["result"]==s] for s in RESULT_ORDER},
 "result_pct6":{s:pct6(D(RCNT[s])/D(10)) for s in RESULT_ORDER},
 "suggestion_counts":{s:CNT[s] for s in SUGGEST_ORDER},
 "major_diff_line_total":len(MAJOR_LINES),
 "received_grade_counts":{g:REC_GRADE_CNT[g] for g in ("S","A","B","C")},
 "expected_grade_counts":{g:EXP_GRADE_CNT[g] for g in ("S","A")},
 "unauthorized_conclusion_counts":{k:UNAUTH_CONCL_CNT[k] for k in ("RMA有效但超授权行","RMA已取消仍收货","无RMA授权记录")},
 "rma_amt_stdev":RMA_AMT_STDEV,
 "batch_row_counts":{k:BATCH_CNT[k] for k in sorted(BATCH_CNT)},
}

skill_desc="退货逆向履约工作流是“供应链与履约”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退货从RMA授权、逆向物流运输、收货签收、质检分级到差异核实与回库上架的全链路质量门禁。"
roles="逆向履约专员、退货仓库主管、客服售后专员、逆向物流专员、财务结算专员、运营经理"
ability_options="退货收货差异识别 ||| RMA预期与实收比对 ||| 逆向质检分级判定 ||| 差异金额测算 ||| 未授权收货核实 ||| 差异处理建议输出"

prompt=f"""你是{ENTITY}退货仓逆向履约专员。{BATCH}收货区间为{RECV_START.isoformat()}至{RECV_END.isoformat()}，需对10张RMA授权单的30行预期明细完成收货差异核验，输出《退货收货差异核验报告.xlsx》，供差异处理、未授权收货核实、残品折价入库和报废核销使用。

现提供：附件01退货核验任务书与差异规则（四维比对口径、差异金额测算口径、质检分级与处理建议优先级、统计闭合口径）；附件02 SKU与配件价目（8个SKU单价、5项配件单价、S/A/B/C四级残值率）；附件03 RMA授权明细（30行预期：SKU/数量/等级/配件）；附件04 实收质检明细（32行实收，含批次、日期、QC备注）；附件05 RMA生命周期与核实口径（11张RMA状态台账、5个收货批次、未授权核实规则）。

请完成：①按RMA号|行号核对键将预期与实收逐行比对，完成SKU/数量/等级/配件四维判定（SKU不符行实物存疑，不再比对配件）；②按残值率判定等级降级，实收残值率低于预期即等级差异；③测算四类差异金额：数量差异金额=(实收-预期)×预期单价、SKU价差金额=预期数量×(预期单价-实收单价)、等级折价金额=实收数量×实收单价×(预期残值率-实收残值率)、配件缺失金额=Σ缺失配件单价，并输出差异金额合计；④核实未授权收货：核对键不在授权明细即未授权，再按生命周期区分无RMA记录/已取消/有效但超授权，输出核实结论与暂扣处置；⑤按处理建议优先级输出逐行处理建议、责任岗位、SLA与处理时限，判定RMA级结论（差异重大/差异处理/无差异）；⑥完成差异行数、金额分项、RMA结论、处理建议分布与QC分级分布的统计闭合，所有勾稽差为0。

注意：本题只做收货差异核验与处理建议输出，不执行回库上架、退款结算或权限操作。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；30行预期×4维、32行实收、授权29+未授权3必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《退货收货差异核验报告》目标结论
（{ENTITY} · {BATCH} · 收货区间{RECV_START.isoformat()}至{RECV_END.isoformat()} · 核验基准日{VERIFY_DATE.isoformat()}）

一、总体结论
10张RMA授权单、30行预期明细完成四维比对；实收核验32行，其中已授权29行、未授权收货3行。四维差异行18行、占比{pct6(D(18)/D(30))}，无差异行12行。授权行差异金额合计{AMT["total"]:.2f}元，未授权收货货值{UNAUTH_TOTAL:.2f}元，全量差异口径{GRAND_TOTAL:.2f}元。RMA结论：差异重大{RCNT["差异重大"]}单、差异处理{RCNT["差异处理"]}单、无差异{RCNT["无差异"]}单。

二、四维比对结果
SKU不符{DIM["sku_diff"]}行（RMA-2603 L1实收宽口径款、RMA-2608 L1实收湿巾）；数量差异{DIM["qty_diff"]}行，其中少收{DIM["qty_short"]}行（含整行未收RMA-2605 L1）、多收{DIM["qty_over"]}行；等级降级{DIM["grade_diff"]}行；配件缺失{DIM["acc_lines"]}行共{DIM["acc_pcs"]}件、金额{AMT["acc"]:.2f}元。多收配件不计差异（如RMA-2601 L3、RMA-2608 L3）。

三、差异金额测算
数量差异金额{AMT["qty"]:.2f}元（少收净额68.00元，多收与少收对冲后为-68.00）、SKU价差金额{AMT["sku"]:.2f}元、等级折价金额{AMT["grade"]:.2f}元（C级报废3行占289.00元）、配件缺失金额{AMT["acc"]:.2f}元，合计{AMT["total"]:.2f}元；未授权收货货值{UNAUTH_TOTAL:.2f}元。预期货值合计{EXP_VAL_TOT:.2f}元、实收货值合计{REC_VAL_TOT:.2f}元。

四、未授权收货核实
3行未授权收货分属三类：RMA-2603 L9超授权行（实收2包湿巾，{float(UNAUTH_AMT[("RMA-2603","L9")]):.2f}元）、RMA-2611已取消仍收货（{float(UNAUTH_AMT[("RMA-2611","L1")]):.2f}元）、RMA-2699无RMA授权记录（{float(UNAUTH_AMT[("RMA-2699","L1")]):.2f}元），均暂扣核实。

五、处理建议与队列
9类处理建议分布：正常入库{CNT["正常入库"]}、少收挂账{CNT["少收挂账"]}、多收待确认{CNT["多收待确认"]}、补收配件{CNT["补收配件"]}、残品折价入库{CNT["残品折价入库"]}、降级折价入库{CNT["降级折价入库"]}、报废处理{CNT["报废处理"]}、退回发货方核实{CNT["退回发货方核实"]}、整行未收挂账{CNT["整行未收挂账"]}。重大差异行{len(MAJOR_LINES)}行进入优先队列，处理时限按核验基准日{VERIFY_DATE.isoformat()}加SLA天数计算。

六、交付要求
交付物须保留30行四维比对明细、32行实收核验、10张RMA总览、18行差异处理队列与全部勾稽校验；统计表须闭合30行预期、32行实收、授权29+未授权3、差异18+无差异12、金额分项合计563.40元、未授权366.00元、RMA结论10单，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以附件01为准，核对键=RMA号|行号；等级按残值率1.00/0.90/0.60/0.00判定降级，配件按行级计价，多收配件不计差异。",
 "建立比对底稿：将附件03预期30行与附件04实收32行按核对键连接，逐行输出SKU/数量/等级/配件四维判定与差异类型。",
 "复算差异金额：按四公式分项计算数量差异、SKU价差、等级折价、配件缺失金额，求和得差异金额合计；未授权行按实收数量×实收单价单列。",
 "核实未授权收货：对3行未授权行回查附件05生命周期台账，区分无RMA记录、已取消、有效但超授权三类，输出暂扣核实结论。",
 "判定处理建议：按整行未收→SKU不符→C级→B级→少收→多收→配件缺失→等级降级→正常入库优先级逐行给出建议、责任岗位、SLA与处理时限；汇总RMA级结论。",
 "编制报告与闭合：输出总览、RMA总览、明细比对、实收核验、差异队列、统计勾稽与说明快照；复核30/32/18/12行数、563.40/366.00/929.40元金额与10单结论勾稽差均为0。",
]

rubrics=[
 ["四维比对完整性与口径正确","30行预期明细须逐行完成SKU/数量/等级/配件四维判定；差异行18行、无差异行12行；不得跳行或合并行","收货差异核验的核心是逐行四维证据，任何一维漏判都会改变差异金额与处理建议","附件01比对规则、附件03/04明细、交付物明细四维比对","差异行18、无差异12、合计30，容差±0","允许调整列顺序，但每行四维判定、差异类型与证据字段必须可追溯","只给RMA汇总不列行级比对、或四维只判两维——比对失败"],
 ["SKU不符与数量差异判定正确","SKU不符2行（RMA-2603 L1实收宽口径款、RMA-2608 L1实收湿巾）；数量差异6行=少收4（含整行未收1）+多收2","SKU错发与数量错退是逆向履约最高发的两类差异，直接影响货权与退款","附件03/04明细、交付物明细四维比对","SKU不符2、数量差异6、少收4、多收2，容差±0","允许把整行未收单列少收口径，但不得遗漏或重复计数","把多收配件当SKU不符、把少收1件与整行未收混为一谈——判定错误"],
 ["等级降级与残值率判定正确","9行等级降级：S→B两行、S→C两行、A→B两行、S→A两行（含数量复合行）、A→C一行；残值率按1.00/0.90/0.60/0.00取值","等级降级决定折价金额与残品/报废处置，残值率口径必须与附件02一致","附件02等级参数、交付物明细四维比对","等级降级9行；折价金额合计534.40元，容差±0.01","允许升级不计差异的口径说明，但降级判定不得含糊","按主观新旧程度判级、不用残值率或漏算复合行——分级错误"],
 ["配件缺失识别正确","5行配件缺失共6件、金额47.00元：2602L3缺数据线、2603L3缺量勺+说明书、2604L3/2608L2/2610L3各缺说明书；多收配件不计差异","配件是母婴电器与套装退货的高频缺失项，按行级计价避免与数量混算","附件02配件价目、交付物明细四维比对","配件缺失5行6件47.00元，容差±0.01","允许把配件缺失并入差异类型文字，但件数与金额必须分项可复算","把多收配件计为缺失、按件数乘数量重复计价——配件口径错误"],
 ["未授权收货核实正确","3行未授权收货分三类：RMA-2603 L9有效但超授权118.00元、RMA-2611已取消仍收货49.00元、RMA-2699无RMA授权记录199.00元；均暂扣核实","未授权收货必须先核实授权状态再决定入库或退回，分类决定处置路径","附件05生命周期与核实口径、交付物实收核验与未授权","未授权3行、货值366.00元、三类各1行，容差±0","允许把已取消单归入无授权记录，但必须给出暂扣核实结论","把超授权行当正常差异、漏掉RMA-2699无单收货或未核实生命周期——核实失败"],
 ["差异金额测算与勾稽正确","授权行差异金额合计563.40元=数量差异-68.00+SKU价差50.00+等级折价534.40+配件缺失47.00；未授权货值366.00元；全量口径929.40元","金额测算是退货核验的财务出口，四分项必须与合计闭合且符号约定一致","附件01金额口径、交付物差异统计与勾稽","分项合计563.40、未授权366.00、全量929.40，勾稽差0.00，容差±0.01","允许增设账龄或责任方分析，但四分项口径不得改变","金额无法闭合、少收多收不分符号、把未授权货值并入差异合计——测算错误"],
 ["处理建议优先级正确","9类建议分布：正常入库12、少收挂账3、多收待确认2、补收配件2、残品折价入库4、降级折价入库1、报废处理3、退回发货方核实2、整行未收挂账1；重大差异行6行","处理建议决定仓库动作，优先级错误会把报废/退回件误当正常入库","附件01分级处理规则、交付物明细四维比对/差异处理队列","分布如上合计30，重大行6，容差±0","允许调整建议文案但优先级顺序（未收→SKU→C→B→数量→配件→降级）不得颠倒","SKU不符行给正常入库、C级行给残品折价、未收行遗漏——优先级错误"],
 ["RMA级结论与执行队列正确","RMA结论：差异重大4单（2603/2605/2607/2608）、差异处理5单（2601/2602/2604/2609/2610）、无差异1单（2606）；队列18行含岗位、SLA与处理时限","RMA结论是核验报告的决策层输出，队列把行级建议转为可执行任务","附件01处理规则、交付物RMA收货总览/差异处理队列","结论4/5/1合计10；队列18行，容差±0","允许按首要差异排序队列，但每行岗位、SLA、时限必须与建议类型对应","把差异处理单误判重大、无差异单带差异行、队列漏行——结论错误"],
 ["统计闭合、舍入与精度正确","30行预期、32行实收、授权29+未授权3、差异18+无差异12、金额分项合计563.40、未授权366.00、RMA结论10单；金额Decimal+ROUND_HALF_UP两位、百分比6位小数","审计报告必须可复算，勾稽差和精度直接影响财务与合规可信度","附件01统计口径、交付物差异统计与勾稽","占比18/30=60.000000%；勾稽差0.00，容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["退货逆向履约治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处理3行报废/C级核销289.00元折价损失、2行SKU错发退回发货方、3行未授权收货暂扣核实366.00元，或将配件缺失6件纳入供应商包装核查","加分项考察把核验底稿转化为逆向履约改进决策的能力","交付物核验结论总览、差异处理队列、差异统计与勾稽","建议必须引用具体RMA、行号、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进队列或复盘未授权收货来源","只复述结论、无数据支撑，或建议绕过核实直接入库——不构成加分"],
]

spec={
 "tid":TID,"s2":"退货逆向履约工作流","s3":"识别退货收货差异","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年母婴电商逆向物流与退货仓管理经验，主导过退货收货差异核验、逆向质检分级与未授权收货核实；熟悉RMA授权明细比对、SKU/数量/等级/配件四维差异识别、残值率折价测算、差异处理建议与SLA编排；能够把退货收货台账转化为可审计、可复算、可执行的差异核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_退货核验任务书与差异规则.xlsx；附件02_SKU与配件价目.xlsx；附件03_RMA授权明细.xlsx；附件04_实收质检明细.xlsx；附件05_RMA生命周期与核实口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为收货差异核验不是单表状态检查。附件01固化四维比对口径、差异金额四公式、质检分级与处理建议优先级、统计闭合口径；附件02提供8个SKU单价、5项配件单价与S/A/B/C残值率；附件03提供30行RMA预期明细（SKU/数量/等级/配件）；附件04提供32行实收质检记录（批次/日期/QC备注）；附件05提供11张RMA生命周期状态、5个收货批次与未授权核实规则。缺任一附件，四维比对、金额测算、未授权分类或勾稽闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"退货收货差异核验报告.xlsx（deliverables/，7个工作表：核验结论总览/RMA收货总览/明细四维比对/实收核验与未授权/差异处理队列/差异统计与勾稽/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出批次、区间、基准日与关键结论数字；RMA总览保留10单预期/实收/差异/未授权汇总；明细比对保留30行四维判定、差异类型、金额分项与处理建议；实收核验保留32行授权核验、未授权分类与暂扣结论；差异队列给出18行差异的岗位、SLA与时限；统计勾稽闭合全部计数与金额；说明表保存规则与源数据快照。该底稿是差异处理、未授权核实和残品/报废处置的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"逆向履约专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="退货收货差异识别 \\|\\|\\| RMA预期与实收比对 \\|\\|\\| 逆向质检分级判定 \\|\\|\\| 差异金额测算 \\|\\|\\| 未授权收货核实 \\|\\|\\| 差异处理建议输出 [6/6]"
task_md=f'''---
title: 识别退货收货差异 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别退货收货差异 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 识别退货收货差异 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 退货仓收货差异核验。收货区间{RECV_START.isoformat()}至{RECV_END.isoformat()}，核验基准日{VERIFY_DATE.isoformat()}。对象为10张RMA授权单、30行预期明细与32行实收质检记录（含未授权3行）。任务链路为四维比对→等级分级→差异金额测算→未授权核实→处理建议输出→统计勾稽闭合。

## 与同波其他题区隔

- 本题只做**收货差异识别与处理建议输出**，不执行回库上架、退款结算或权限操作。
- 核心证据是RMA预期与实收的SKU/数量/等级/配件四维比对、残值率分级、差异金额四公式与未授权收货分类。
- 结论分三层：行级处理建议（9类）、RMA级结论（差异重大/差异处理/无差异）、未授权核实结论（3类）。
- 场景锚点为退货仓收货差异核验，不是退货入库上架、换货联动或逆向成本归集。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- RMA：10单；预期明细30行；实收32行（授权29+未授权3）。
- 差异：差异行{len(DIFF_LINES)}、无差异{len(CLEAN_LINES)}；SKU不符{DIM["sku_diff"]}、数量差异{DIM["qty_diff"]}（少{DIM["qty_short"]}/多{DIM["qty_over"]}）、等级降级{DIM["grade_diff"]}、配件缺失{DIM["acc_lines"]}行{DIM["acc_pcs"]}件。
- 金额：数量差异{AMT["qty"]:.2f}、SKU价差{AMT["sku"]:.2f}、等级折价{AMT["grade"]:.2f}、配件缺失{AMT["acc"]:.2f}，合计{AMT["total"]:.2f}元；未授权{UNAUTH_TOTAL:.2f}元；全量{GRAND_TOTAL:.2f}元。
- 结论：差异重大{RCNT["差异重大"]}、差异处理{RCNT["差异处理"]}、无差异{RCNT["无差异"]}；处理建议9类分布合计30。
- 未授权：3行分三类（超授权/已取消/无单），货值366.00元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_退货核验任务书与差异规则.xlsx、附件02_SKU与配件价目.xlsx、附件03_RMA授权明细.xlsx、附件04_实收质检明细.xlsx、附件05_RMA生命周期与核实口径.xlsx
- `deliverables/`（1）：退货收货差异核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 识别退货收货差异 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别退货收货差异

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 识别退货收货差异 |
| 场景 | 退货仓收货差异核验：RMA预期vs实收四维比对、逆向质检分级、差异金额测算、未授权收货核实、处理建议输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：退货收货差异识别、RMA预期与实收比对、逆向质检分级判定、差异金额测算、未授权收货核实、差异处理建议输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 批次：{BATCH}；收货区间{RECV_START.isoformat()}至{RECV_END.isoformat()}；核验基准日{VERIFY_DATE.isoformat()}。
- 对象：10张RMA授权单、30行预期明细、32行实收质检记录（授权29+未授权3）。
- 四维比对：SKU逐字符、数量差值、等级按残值率（S1.00/A0.90/B0.60/C0.00）、配件编码在实收串中查找。
- 差异金额：数量差异=(实收-预期)×预期单价；SKU价差=预期数量×(预期-实收单价)；等级折价=实收数量×实收单价×残值率差；配件缺失=Σ缺失配件单价（行级）。
- 处理建议优先级：整行未收→SKU不符→C级→B级→少收→多收→配件缺失→等级降级→正常入库。
- 未授权分类：无RMA记录/已取消仍收货/有效但超授权，均暂扣核实。

## 与同波题目的实质区隔

本题是 wave70「退货逆向履约工作流」P1题，聚焦**收货差异识别**，不进入库存状态流转（T2/T3）、成本归集（T4）、物流单证核验（T5）或分流规则（T6/T7）。与更新退货库存状态题相比，本题不判定回架/残品/报废四态流转去向，只输出质检分级与差异处理建议；与记录逆向履约成本题相比，本题只测算差异金额，不做全链路成本归集；与匹配退货分流规则题相比，本题是逐行证据核验，不是规则引擎命中。

## 关键数字（stats.json实算）

- 覆盖：10单、30行预期、32行实收；授权29+未授权3闭合。
- 差异：18行差异+12行无差异；SKU不符2、数量差异6（少4/多2）、等级降级9、配件缺失5行6件。
- 金额：数量差异{AMT["qty"]:.2f}、SKU价差{AMT["sku"]:.2f}、等级折价{AMT["grade"]:.2f}、配件缺失{AMT["acc"]:.2f}；合计{AMT["total"]:.2f}；未授权{UNAUTH_TOTAL:.2f}；全量{GRAND_TOTAL:.2f}。
- 结论：差异重大{RCNT["差异重大"]}（2603/2605/2607/2608）、差异处理{RCNT["差异处理"]}（2601/2602/2604/2609/2610）、无差异{RCNT["无差异"]}（2606）。
- 判例：SKU不符=2603L1/2608L1；整行未收=2605L1；C级报废=2603L3/2607L3/2608L2；未授权=2603L9/2611L1/2699L1。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_退货核验任务书与差异规则.xlsx、附件02_SKU与配件价目.xlsx、附件03_RMA授权明细.xlsx、附件04_实收质检明细.xlsx、附件05_RMA生命周期与核实口径.xlsx
- deliverables/：退货收货差异核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"batch":BATCH,"recv_start":RECV_START.isoformat(),"recv_end":RECV_END.isoformat(),"verify_date":VERIFY_DATE.isoformat(),
 "rma_summary":{rma:dict(order=RMAS[rma][0],buyer=RMAS[rma][1],reason=RMAS[rma][2],status=LC_STATUS[rma],exp_qty=RMA_STATS[rma]["exp_qty"],exp_value=float(RMA_STATS[rma]["exp_val"]),rec_qty=RMA_STATS[rma]["rec_qty"],rec_value=float(RMA_STATS[rma]["rec_val"]),diff_lines=RMA_STATS[rma]["diff_n"],major_lines=RMA_STATS[rma]["major_n"],unauth_rows=RMA_STATS[rma]["unauth_n"],diff_amount=float(RMA_STATS[rma]["amt"]),unauth_amount=float(RMA_STATS[rma]["uamt"]),result=RMA_STATS[rma]["result"]) for rma in RMAS},
 "line_detail":[{k:(float(v) if isinstance(v,Decimal) else v) for k,v in l.items() if k not in ("rec","racc","missing","ea1","ea2","ea3")} for l in LINES],
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"diff_total":stats["amount_diff_total"],"grand_total":stats["grand_total"]},ensure_ascii=False))
