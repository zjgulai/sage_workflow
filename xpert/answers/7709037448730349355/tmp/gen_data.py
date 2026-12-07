#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037448730349355 全渠道异常退款识别与处置分级。"""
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

TID = "7709037448730349355"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
W_START = date(2026, 8, 1)
W_END = date(2026, 10, 29)
AS_OF = date(2026, 10, 31)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 阈值（全部含等于口径）
AMT_HI = D("500.00")      # O1 单笔退款金额阈值
PRICE_HI = D("200.00")    # O2 仅退款商品单价阈值
AMT_MID = D("300.00")     # O3/O4 金额阈值
C_RATE = D("0.30")        # C1 客户退款率阈值
C_COUNT = 6               # C2 客户有效退款笔数阈值
C_REASON = D("0.40")      # C3 无理由退款金额占比阈值

# 客户主数据：id, 昵称, 主渠道, 窗口内订单数, 窗口销售金额, 历史标记
CUSTOMER_ROWS = [
 ("C-01","晴空妈咪","天猫",42,"9800.00","正常"),
 ("C-02","豆豆的妈","京东",35,"8200.00","正常"),
 ("C-03","安安宝妈","抖音",28,"6500.00","正常"),
 ("C-04","糖糖麻麻","小红书",22,"5400.00","正常"),
 ("C-05","贝贝爸爸","拼多多",18,"4100.00","正常"),
 ("C-06","蒂蒂妈妈","天猫",25,"6000.00","正常"),
 ("C-07","悠悠宝妈","抖音",20,"4800.00","正常"),
 ("C-08","乐乐妈妈","天猫",30,"7000.00","正常"),
 ("C-09","菲菲妈咪","京东",15,"3600.00","正常"),
 ("C-10","楚楚妈妈","小红书",12,"2900.00","正常"),
 ("C-11","丹丹宝妈","拼多多",10,"2400.00","正常"),
 ("C-12","安琪妈妈","淘宝",16,"3800.00","正常"),
 ("C-13","米娅妈妈","抖音",8,"1900.00","正常"),
 ("C-14","可可爸爸","天猫",5,"1200.00","正常"),
 ("C-15","小宝弟弟","京东",9,"2100.00","正常"),
 ("C-16","乐乐妹妹","拼多多",7,"1600.00","正常"),
 ("C-17","安安哥哥","抖音",11,"2600.00","正常"),
 ("C-18","菲菲姐姐","小红书",6,"1400.00","正常"),
 ("C-19","豆豆妹妹","淘宝",8,"1800.00","正常"),
 ("C-20","贝贝哥哥","天猫",4,"900.00","正常"),
]

# 退款记录：rid, 客户, 渠道, 类目, 商品单价, 退款金额, 退款类型, 退款原因, 申请日期, 状态, 是否部分退款
ORDER_ROWS = [
 ("R-001","C-01","天猫","奶粉","358.00","358.00","退货退款","质量问题","2026-08-03","已完成","否"),
 ("R-002","C-01","京东","奶粉","328.00","328.00","仅退款","无理由退款","2026-08-05","已完成","否"),
 ("R-003","C-01","抖音","纸尿裤","189.00","189.00","退货退款","无理由退款","2026-08-06","已完成","否"),
 ("R-004","C-01","小红书","辅食","320.00","320.00","仅退款","无理由退款","2026-08-08","已完成","否"),
 ("R-005","C-01","天猫","奶粉","358.00","358.00","退货退款","质量问题","2026-08-20","已完成","否"),
 ("R-006","C-01","京东","纸尿裤","199.00","199.00","退货退款","描述不符","2026-09-15","已完成","否"),
 ("R-007","C-01","抖音","洗护","156.00","156.00","仅退款","不想要了","2026-10-10","已完成","否"),
 ("R-008","C-02","天猫","奶粉","366.00","366.00","退货退款","质量问题","2026-08-10","已完成","否"),
 ("R-009","C-02","京东","纸尿裤","210.00","210.00","退货退款","无理由退款","2026-08-12","已完成","否"),
 ("R-010","C-02","抖音","推车配件","520.00","520.00","仅退款","无理由退款","2026-09-02","已完成","否"),
 ("R-011","C-02","小红书","辅食","145.00","145.00","退货退款","拍错重拍","2026-09-20","已完成","否"),
 ("R-012","C-02","拼多多","洗护","98.00","98.00","退货退款","物流问题","2026-10-15","已完成","否"),
 ("R-013","C-03","天猫","奶粉","388.00","388.00","退货退款","质量问题","2026-08-07","已完成","否"),
 ("R-014","C-03","京东","纸尿裤","225.00","225.00","退货退款","无理由退款","2026-08-09","已完成","否"),
 ("R-015","C-03","抖音","推车配件","560.00","560.00","仅退款","无理由退款","2026-08-11","已完成","否"),
 ("R-016","C-03","小红书","辅食","178.00","178.00","退货退款","描述不符","2026-09-05","已完成","否"),
 ("R-017","C-03","拼多多","洗护","132.00","132.00","退货退款","质量问题","2026-09-28","已完成","否"),
 ("R-018","C-03","淘宝","玩具","210.00","210.00","退货退款","无理由退款","2026-10-20","已完成","否"),
 ("R-019","C-04","天猫","奶粉","402.00","402.00","退货退款","质量问题","2026-08-15","已完成","否"),
 ("R-020","C-04","小红书","纸尿裤","236.00","236.00","仅退款","无理由退款","2026-09-10","已完成","否"),
 ("R-021","C-04","抖音","辅食","167.00","167.00","退货退款","尺码不合","2026-10-05","已完成","否"),
 ("R-022","C-05","拼多多","推车配件","500.00","500.00","退货退款","质量问题","2026-08-22","已完成","否"),
 ("R-023","C-05","天猫","洗护","88.00","88.00","退货退款","不想要了","2026-09-18","已完成","否"),
 ("R-024","C-05","京东","玩具","320.00","320.00","退货退款","质量问题","2026-10-25","已完成","否"),
 ("R-025","C-06","天猫","奶粉","375.00","375.00","退货退款","质量问题","2026-08-18","已完成","否"),
 ("R-026","C-06","京东","纸尿裤","218.00","218.00","退货退款","无理由退款","2026-09-08","已完成","否"),
 ("R-027","C-06","抖音","辅食","142.00","142.00","退货退款","拍错重拍","2026-10-02","已完成","否"),
 ("R-028","C-07","天猫","奶粉","400.00","400.00","退货退款","质量问题","2026-08-25","已完成","否"),
 ("R-029","C-07","京东","纸尿裤","380.00","380.00","退货退款","质量问题","2026-09-12","已完成","否"),
 ("R-030","C-07","抖音","辅食","360.00","360.00","退货退款","描述不符","2026-09-30","已完成","否"),
 ("R-031","C-07","小红书","洗护","300.00","300.00","仅退款","无理由退款","2026-10-18","已完成","否"),
 ("R-032","C-08","天猫","奶粉","410.00","410.00","退货退款","质量问题","2026-08-05","已完成","否"),
 ("R-033","C-08","京东","纸尿裤","240.00","240.00","退货退款","无理由退款","2026-08-14","已完成","否"),
 ("R-034","C-08","抖音","推车配件","480.00","480.00","退货退款","无理由退款","2026-08-23","已完成","否"),
 ("R-035","C-08","小红书","辅食","195.00","195.00","退货退款","质量问题","2026-09-02","已完成","否"),
 ("R-036","C-08","拼多多","洗护","158.00","158.00","退货退款","不想要了","2026-09-20","已完成","否"),
 ("R-037","C-08","淘宝","玩具","220.00","220.00","退货退款","无理由退款","2026-10-08","已完成","否"),
 ("R-038","C-09","天猫","奶粉","388.00","388.00","退货退款","质量问题","2026-08-01","已完成","否"),
 ("R-039","C-09","京东","纸尿裤","205.00","205.00","退货退款","无理由退款","2026-10-29","已完成","否"),
 ("R-040","C-09","抖音","辅食","176.00","176.00","退货退款","质量问题","2026-10-30","已完成","否"),
 ("R-041","C-09","小红书","洗护","145.00","145.00","退货退款","不想要了","2026-07-31","已完成","否"),
 ("R-042","C-10","天猫","奶粉","395.00","395.00","退货退款","质量问题","2026-08-12","已撤销","否"),
 ("R-043","C-10","京东","纸尿裤","230.00","230.00","仅退款","无理由退款","2026-09-03","处理中","否"),
 ("R-044","C-10","抖音","辅食","168.00","168.00","退货退款","质量问题","2026-09-25","已拒绝","否"),
 ("R-045","C-10","小红书","洗护","150.00","150.00","退货退款","拍错重拍","2026-10-12","已完成","否"),
 ("R-046","C-11","拼多多","推车配件","620.00","310.00","退货退款","质量问题","2026-08-28","已完成","是"),
 ("R-047","C-11","天猫","奶粉","366.00","366.00","退货退款","无理由退款","2026-09-15","已完成","否"),
 ("R-048","C-11","京东","纸尿裤","225.00","112.50","仅退款","无理由退款","2026-10-08","已完成","是"),
 ("R-049","C-12","淘宝","奶粉","350.00","350.00","退货退款","质量问题","2026-09-01","已完成","否"),
 ("R-050","C-12","京东","纸尿裤","215.00","215.00","退货退款","质量问题","2026-09-04","已完成","否"),
 ("R-051","C-12","抖音","辅食","180.00","180.00","退货退款","无理由退款","2026-09-06","已完成","否"),
 ("R-052","C-12","小红书","洗护","140.00","140.00","退货退款","拍错重拍","2026-09-20","已完成","否"),
 ("R-053","C-13","抖音","服饰","200.00","200.00","仅退款","无理由退款","2026-08-19","已完成","否"),
 ("R-054","C-13","天猫","玩具","260.00","260.00","退货退款","质量问题","2026-09-27","已完成","否"),
 ("R-055","C-14","天猫","奶粉","320.00","320.00","退货退款","质量问题","2026-08-30","已完成","否"),
 ("R-056","C-14","京东","纸尿裤","190.00","190.00","退货退款","质量问题","2026-10-15","已完成","否"),
 ("R-057","C-15","拼多多","洗护","120.00","120.00","退货退款","质量问题","2026-09-09","已完成","否"),
 ("R-058","C-17","抖音","辅食","155.00","155.00","退货退款","拍错重拍","2026-08-21","已完成","否"),
 ("R-059","C-17","小红书","奶粉","340.00","340.00","退货退款","质量问题","2026-10-03","已完成","否"),
 ("R-060","C-18","淘宝","玩具","175.00","175.00","退货退款","描述不符","2026-09-14","已完成","否"),
 ("R-061","C-19","京东","纸尿裤","205.00","205.00","退货退款","无理由退款","2026-08-26","已完成","否"),
 ("R-062","C-19","抖音","洗护","98.00","98.00","退货退款","不想要了","2026-09-19","已完成","否"),
 ("R-063","C-19","天猫","辅食","160.00","160.00","退货退款","质量问题","2026-10-22","已完成","否"),
 ("R-064","C-20","天猫","奶粉","280.00","280.00","退货退款","质量问题","2026-09-05","已完成","否"),
]

# 渠道销售金额台账（附件04）：渠道, 窗口销售金额（合计=客户销售合计78000.00）
CHANNEL_SALES = [
 ("天猫","24000.00"),("京东","16000.00"),("抖音","14000.00"),
 ("小红书","12000.00"),("拼多多","8000.00"),("淘宝","4000.00"),
]
CHANNELS = [c for c,_s in CHANNEL_SALES]
CATEGORIES = ["奶粉","纸尿裤","辅食","洗护","服饰","玩具","推车配件"]
RTYPES = ["退货退款","仅退款"]
REASONS = ["质量问题","无理由退款","拍错重拍","尺码不合","描述不符","物流问题","不想要了"]

# ---------- 计算 ----------
ORDERS = []
for row in ORDER_ROWS:
    rid,cid,ch,cat,price,amount,rtype,reason,day,status,partial = row
    price, amount = D(price), D(amount)
    d0 = dt(day)
    in_window = W_START <= d0 <= W_END
    effective = status == "已完成" and in_window
    o = dict(rid=rid,cid=cid,channel=ch,cat=cat,price=price,amount=amount,rtype=rtype,
             reason=reason,date=d0,status=status,partial=partial,in_window=in_window,
             effective=effective,
             o1=bool(effective and amount>=AMT_HI),
             o2=bool(effective and rtype=="仅退款" and price>=PRICE_HI),
             o3=bool(effective and reason=="无理由退款" and amount>=AMT_MID),
             o4=bool(effective and partial=="是" and amount>=AMT_MID))
    o["hits"] = int(o["o1"])+int(o["o2"])+int(o["o3"])+int(o["o4"])
    o["abnormal"] = 1 if o["hits"]>0 else 0
    o["exclude"] = "计入" if effective else ("窗口外排除" if not in_window else "状态排除")
    ORDERS.append(o)
ORDER_BY_ID = {o["rid"]:o for o in ORDERS}
ORDER_ROW = {o["rid"]:4+i for i,o in enumerate(ORDERS)}

SIGNAL_O = [("o1","O1高额退款","退款金额≥500.00元"),("o2","O2高价仅退款","仅退款且商品单价≥200.00元"),
            ("o3","O3无理由高额","无理由退款且退款金额≥300.00元"),("o4","O4部分退款高额","部分退款且实退金额≥300.00元")]
SIGNAL_C = [("c1","C1客户退款率","退款金额/窗口销售金额≥30%"),("c2","C2退款笔数","有效退款≥6笔"),
            ("c3","C3无理由占比","无理由退款金额/退款合计≥40%")]

CUSTOMERS = {}
for row in CUSTOMER_ROWS:
    cid,name,ch,orders,sales,hist = row
    sales = D(sales)
    eff = [o for o in ORDERS if o["cid"]==cid and o["effective"]]
    refund_total = money(sum((o["amount"] for o in eff), D("0")))
    reasonless = money(sum((o["amount"] for o in eff if o["reason"]=="无理由退款"), D("0")))
    rate = refund_total / sales if sales else D("0")
    ratio = reasonless / refund_total if refund_total else D("0")
    abnormal_orders = [o for o in eff if o["abnormal"]]
    c = dict(id=cid,name=name,channel=ch,order_count=orders,sales=sales,history=hist,
             refund_count=len(eff),refund_total=refund_total,reasonless_total=reasonless,
             rate=rate,reason_ratio=ratio,
             c1=bool(rate>=C_RATE),c2=bool(len(eff)>=C_COUNT),c3=bool(ratio>=C_REASON))
    c["nc"] = int(c["c1"])+int(c["c2"])+int(c["c3"])
    c["no"] = len(abnormal_orders)
    if c["nc"]>=2 or c["no"]>=4: c["disp"]="暂停退款通道"
    elif c["nc"]==1 or c["no"]>=2: c["disp"]="人工审核限流"
    elif c["no"]==1: c["disp"]="纳入观察名单"
    else: c["disp"]="正常"
    c["abnormal_rids"] = [o["rid"] for o in abnormal_orders]
    CUSTOMERS[cid] = c
CVALUES = list(CUSTOMERS.values())
CUST_ROW = {c["id"]:4+i for i,c in enumerate(CVALUES)}

DISP_ORDER = ["暂停退款通道","人工审核限流","纳入观察名单","正常"]
DISP_ACTION = {
 "暂停退款通道":"暂停该客户全部退款通道；列入高风险名单并复核近30天退款明细",
 "人工审核限流":"退款申请转人工审核；单日退款笔数限流并核验签收凭证",
 "纳入观察名单":"纳入30天观察名单；下次退款申请触发人工复核",
 "正常":"无需处置；纳入常规月度监控",
}
DISP_OWNER = {"暂停退款通道":"风控专员","人工审核限流":"退款运营","纳入观察名单":"客服主管","正常":"—"}
DISP_SLA = {"暂停退款通道":"24小时","人工审核限流":"48小时","纳入观察名单":"7天","正常":"常规监控"}

# ---------- 断言（计数闭合） ----------
EFF = [o for o in ORDERS if o["effective"]]
WIN_EX = [o for o in ORDERS if not o["in_window"]]
STA_EX = [o for o in ORDERS if o["in_window"] and o["status"]!="已完成"]
assert len(ORDERS)==64 and len(EFF)==59 and len(WIN_EX)==2 and len(STA_EX)==3
assert len(WIN_EX)+len(STA_EX)+len(EFF)==len(ORDERS)
ABN = [o for o in EFF if o["abnormal"]]
SIG_TOT = {k:sum(1 for o in EFF if o[k]) for k,_n,_d in SIGNAL_O}
assert len(ABN)==12 and SIG_TOT=={"o1":3,"o2":8,"o3":7,"o4":1}
assert sum(SIG_TOT.values())==19
C_SIG = {k:sum(1 for c in CVALUES if c[k]) for k,_n,_d in SIGNAL_C}
assert C_SIG=={"c1":4,"c2":3,"c3":7} and sum(C_SIG.values())==14
assert sum(1 for c in CVALUES if c["nc"]>=1)==10
DISP_CNT = Counter(c["disp"] for c in CVALUES)
assert {s:DISP_CNT[s] for s in DISP_ORDER}=={"暂停退款通道":4,"人工审核限流":6,"纳入观察名单":2,"正常":8}
REFUND_TOTAL = money(sum((o["amount"] for o in EFF), D("0")))
SALES_TOTAL = money(sum((c["sales"] for c in CVALUES), D("0")))
assert REFUND_TOTAL==D("15450.50") and SALES_TOTAL==D("78000.00")
CH_SALES_TOTAL = money(sum((D(s) for _c,s in CHANNEL_SALES), D("0")))
assert CH_SALES_TOTAL==SALES_TOTAL

# 渠道/类型/类目/状态维度汇总（有效口径）
def split_sum(key, val):
    return money(sum((o["amount"] for o in EFF if o[key]==val), D("0")))
CH_REFUND = {ch:split_sum("channel",ch) for ch in CHANNELS}
TY_REFUND = {t:split_sum("rtype",t) for t in RTYPES}
CAT_REFUND = {t:split_sum("cat",t) for t in CATEGORIES}
assert sum(CH_REFUND.values())==REFUND_TOTAL and sum(TY_REFUND.values())==REFUND_TOTAL and sum(CAT_REFUND.values())==REFUND_TOTAL
STATUS_CNT = Counter(o["status"] for o in ORDERS)
assert STATUS_CNT==Counter({"已完成":61,"已撤销":1,"处理中":1,"已拒绝":1})
ALL_AMOUNT = money(sum((o["amount"] for o in ORDERS), D("0")))
assert ALL_AMOUNT==D("16564.50")

# ---------- 边界案例 ----------
# (id, 类型, 对象类别, 对象id, 判定列, 期望结论, 复核说明)
BC_ROWS = [
 ("BC-01","金额阈值等值","订单","R-022","O1","计入","退款金额500.00元恰等于O1阈值，含等于口径命中高额信号"),
 ("BC-02","退款率阈值等值","客户","C-07","C1","计入","窗口退款率30.000000%恰等于C1阈值，含等于口径命中"),
 ("BC-03","笔数阈值等值","客户","C-08","C2","计入","有效退款6笔恰等于C2阈值，含等于口径命中"),
 ("BC-04","窗口首日","订单","R-038","有效","计入","申请日期2026-08-01为窗口首日，计入有效退款"),
 ("BC-05","窗口末日","订单","R-039","有效","计入","申请日期2026-10-29为窗口末日，计入有效退款"),
 ("BC-06","窗口外次日","订单","R-040","有效","不计入","申请日期2026-10-30超出窗口止点，不计入有效退款"),
 ("BC-07","窗口外前日","订单","R-041","有效","不计入","申请日期2026-07-31早于窗口起点，不计入有效退款"),
 ("BC-08","状态排除-撤销","订单","R-042","有效","不计入","状态为已撤销，不计入有效退款"),
 ("BC-09","状态排除-拒绝","订单","R-044","有效","不计入","状态为已拒绝，不计入有效退款"),
 ("BC-10","状态待核验-处理中","订单","R-043","状态","待核验","状态为处理中，待退款完成后复核是否计入"),
 ("BC-11","部分退款口径","订单","R-046","O4","计入","标价620.00元/实退310.00元，按实退金额判定：O1不命中、O4命中"),
 ("BC-12","部分退款口径","订单","R-048","O4","不计入","实退112.50元低于300.00元阈值，O4不命中；该单仍因O2列入异常单"),
 ("BC-13","单价阈值等值","订单","R-053","O2","计入","商品单价200.00元恰等于O2阈值，含等于口径命中"),
 ("BC-14","分母守卫","客户","C-16","C3","不计入","窗口内无有效退款，退款合计为0，无理由占比按0处理不命中"),
 ("BC-15","跨渠道归并","客户","C-06","笔数","计入","3笔退款分布天猫/京东/抖音3个渠道，归并至C-06客户级统计不重复计"),
]

def bc_verdict(kind, check, target):
    if kind=="订单":
        o=ORDER_BY_ID[target]
        if check=="有效": return "计入" if o["effective"] else "不计入"
        if check=="状态": return "待核验" if o["status"]=="处理中" else ("计入" if o["effective"] else "不计入")
        return "计入" if o[check.lower()] else "不计入"
    c=CUSTOMERS[target]
    if check=="笔数":
        chans={ORDER_BY_ID[r]["channel"] for r in c["abnormal_rids"]} | {o["channel"] for o in ORDERS if o["cid"]==target and o["effective"]}
        return "计入" if c["refund_count"]==3 and len(chans)>=2 else "不计入"
    return "计入" if c[check.lower()] else "不计入"

BC_VERDICTS=[]
for bc_id,bc_type,kind,target,check,expected,note in BC_ROWS:
    v=bc_verdict(kind,check,target)
    assert v==expected,(bc_id,v,expected)
    BC_VERDICTS.append(v)
assert Counter(BC_VERDICTS)==Counter({"计入":8,"不计入":6,"待核验":1})
assert len(BC_ROWS)==15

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

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"识别任务书",f"{ENTITY} · 全渠道异常退款识别任务书",["项目","内容"],[
 ["识别主体",f"{COMPANY}（品牌：{ENTITY}，母婴快消全渠道零售）"],["统计窗口","2026-08-01至2026-10-29，共90天（含首尾）"],["识别基准日","2026-10-31"],
 ["识别对象","20名客户；窗口内退款申请64条"],["输出","全渠道异常退款识别报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"单笔信号规则",f"{ENTITY} · 单笔级异常信号（O1~O4）",["信号","名称","判定口径","阈值"],[
 ["O1","高额退款","有效退款单的退款金额","≥500.00元（含等于）"],
 ["O2","高价仅退款","退款类型为仅退款且商品单价","单价≥200.00元（含等于）"],
 ["O3","无理由高额","退款原因为无理由退款且退款金额","金额≥300.00元（含等于）"],
 ["O4","部分退款高额","标记为部分退款且实际退款金额","实退≥300.00元（含等于）；按实退金额而非标价判定"]],
 [12,16,64,40])
sheet_table(wb,"客户信号规则",f"{ENTITY} · 客户级异常信号（C1~C3）",["信号","名称","判定口径","阈值"],[
 ["C1","客户退款率","窗口内有效退款金额合计/窗口销售金额","≥30%（含等于，保留6位小数）"],
 ["C2","退款笔数","窗口内有效退款笔数","≥6笔（含等于）"],
 ["C3","无理由占比","无理由退款金额/有效退款金额合计","≥40%（含等于）；退款合计为0时按0处理"]],
 [12,16,64,44])
sheet_table(wb,"处置分级规则",f"{ENTITY} · 处置分级归并规则",["处置等级","判定规则","处置动作","主责岗位","复核时限"],[
 ["暂停退款通道","客户命中数≥2 或 异常退款单≥4笔","暂停该客户全部退款通道；列入高风险名单并复核近30天退款明细","风控专员","24小时"],
 ["人工审核限流","客户命中数=1 或 异常退款单2~3笔","退款申请转人工审核；单日退款笔数限流并核验签收凭证","退款运营","48小时"],
 ["纳入观察名单","客户命中数=0 且 异常退款单=1笔","纳入30天观察名单；下次退款申请触发人工复核","客服主管","7天"],
 ["正常","客户命中数=0 且 异常退款单=0笔","无需处置；纳入常规月度监控","—","常规监控"]],
 [16,44,64,14,12])
sheet_table(wb,"口径与勾稽",f"{ENTITY} · 统计口径与勾稽要求",["项目","口径","闭合要求"],[
 ["有效退款","状态=已完成 且 申请日期∈[2026-08-01,2026-10-29]","有效+窗口外+状态排除=全部记录"],
 ["窗口外","申请日期早于2026-08-01或晚于2026-10-29","按申请日期判定，不按完成日期"],
 ["状态排除","已撤销/处理中/已拒绝","处理中案例列入待核验清单"],
 ["金额","全部金额单位人民币元；部分退款按实际退款金额","分项合计=总计，勾稽差=0"],
 ["百分比","比值保留6位小数（0.000000%格式）","分母为0时按0处理，不得报错"],
 ["处置归并","多信号命中归并为单一处置等级，互斥分类","处置分布合计=客户总数"]],[20,72,56])
wb.save(os.path.join(ATT,"附件01_异常退款识别任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"客户档案",f"{ENTITY} · 20名客户档案与经营台账",["客户ID","客户昵称","主渠道","窗口内订单数","窗口销售金额","历史标记"],
 [[c["id"],c["name"],c["channel"],c["order_count"],float(c["sales"]),c["history"]] for c in CVALUES],
 [12,16,12,14,16,12],{4:INT,5:NUM2})
sheet_table(wb,"渠道分布",f"{ENTITY} · 客户主渠道分布",["主渠道","客户数"],
 [[ch,sum(1 for c in CVALUES if c["channel"]==ch)] for ch in CHANNELS],
 [12,12],{2:INT},
 ["客户主渠道为常用下单渠道；单笔退款渠道以退款单明细为准，跨渠道退款归并至客户级统计。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 客户档案字段口径",["字段","说明"],[
 ["窗口内订单数","2026-08-01至2026-10-29内该客户全部有效订单数（销售口径）"],["窗口销售金额","同窗口内订单实付金额合计，作为C1退款率分母"],["主渠道","客户近90天订单量最大的渠道"],["历史标记","历史风控标记；本批全部为正常，无预设黑名单"]],
 [16,100])
wb.save(os.path.join(ATT,"附件02_客户档案与经营台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"退款明细",f"{ENTITY} · 退款申请明细台账（64条）",["退款单号","客户ID","渠道","商品类目","商品单价","退款金额","退款类型","退款原因","申请日期","状态","是否部分退款"],
 [[o["rid"],o["cid"],o["channel"],o["cat"],float(o["price"]),float(o["amount"]),o["rtype"],o["reason"],o["date"],o["status"],o["partial"]] for o in ORDERS],
 [12,10,10,12,12,12,12,14,14,12,14],{5:NUM2,6:NUM2,9:"yyyy-mm-dd"},
 [f"统计窗口：{W_START.isoformat()}至{W_END.isoformat()}；识别基准日：{AS_OF.isoformat()}。金额单位人民币元；部分退款按实际退款金额列判定。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 退款明细字段口径",["字段","说明"],[
 ["商品单价","商品标价/单件应付金额；部分退款时退款金额小于商品单价"],["退款金额","本次实际退款金额，部分退款按实退金额计"],["退款类型","退货退款=退货并退款；仅退款=未退货直接退款"],["退款原因","平台退款原因枚举：质量问题/无理由退款/拍错重拍/尺码不合/描述不符/物流问题/不想要了"],["申请日期","退款申请提交日期；窗口与信号判定均以申请日期为准"],["状态","已完成/处理中/已拒绝/已撤销；仅已完成计入有效退款"],["是否部分退款","是=退款金额小于商品应付金额；金额判定一律用退款金额列"]],
 [16,100])
wb.save(os.path.join(ATT,"附件03_退款申请明细台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道销售台账",f"{ENTITY} · 渠道销售金额台账（90天）",["渠道","窗口销售金额","占比说明"],
 [[ch,float(s),"渠道维度平台汇总"] for ch,s in CHANNEL_SALES],
 [12,16,20],{2:NUM2},
 [f"六渠道销售金额合计=78000.00元，与附件02客户窗口销售金额合计一致，用于双维度勾稽；渠道退款金额以附件03有效退款单汇总。"])
sheet_table(wb,"勾稽口径",f"{ENTITY} · 渠道台账勾稽口径",["项目","口径","闭合要求"],[
 ["渠道合计","六渠道销售金额之和","=客户窗口销售金额合计78000.00元"],["渠道退款","按退款单渠道字段汇总有效退款金额","六渠道退款合计=有效退款总额"],["渠道退款率","渠道有效退款金额/渠道销售金额","保留6位小数；分母为0按0处理"]],
 [16,64,64])
wb.save(os.path.join(ATT,"附件04_渠道销售金额台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"处置矩阵",f"{ENTITY} · 处置分级判定矩阵",["处置等级","判定规则","排除条件","处置动作","主责岗位","复核时限"],[
 ["暂停退款通道","客户命中数≥2 或 异常退款单≥4笔","无","暂停全部退款通道；列入高风险名单","风控专员","24小时"],
 ["人工审核限流","客户命中数=1 或 异常退款单2~3笔","未达暂停条件","退款转人工审核；单日限流","退款运营","48小时"],
 ["纳入观察名单","客户命中数=0 且 异常退款单=1笔","无异常单或多信号命中","纳入30天观察；下次退款人工复核","客服主管","7天"],
 ["正常","客户命中数=0 且 异常退款单=0笔","任一信号命中","无需处置；常规月度监控","—","常规监控"]],
 [16,44,22,52,12,12])
sheet_table(wb,"边界核验口径",f"{ENTITY} · 边界案例核验口径（须逐案复核）",["边界类型","核验要点","判定方向"],[
 ["阈值等值","金额=500.00/300.00、单价=200.00、笔数=6、退款率=30%、占比=40%","含等于口径命中"],
 ["窗口首尾日","申请日期=2026-08-01或2026-10-29","计入有效退款"],
 ["窗口外日期","申请日期<2026-08-01或>2026-10-29","不计入有效退款"],
 ["非常规状态","已撤销/已拒绝/处理中","撤销与拒绝不计入；处理中列待核验"],
 ["部分退款口径","标价与实退金额不一致","一律按实退金额判定信号"],
 ["跨渠道归并","同一客户多渠道退款","归并客户级统计，不按渠道重复计数"],
 ["零分母守卫","客户无有效退款时占比分母=0","占比按0处理，不得报错或误命中"]],
 [18,72,44])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["记录闭合","全部记录=有效+窗口外+状态排除","三类互斥且合计=64"],["客户闭合","处置等级互斥","四级合计=20"],["清单闭合","异常单清单+正常单=有效退款单","异常单数与客户异常单数交叉一致"],["金额勾稽","渠道/类型/类目分项合计=有效退款总额","所有勾稽差=0.00"],["百分比","比值=分子/分母","0.000000%；分母为0按0处理"]],
 [16,64,64])
wb.save(os.path.join(ATT,"附件05_处置矩阵与边界核验口径.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="识别结论总览"
ws.cell(1,1,f"{ENTITY} · 全渠道异常退款识别报告").font=TF; ws.merge_cells("A1:H1")
for row,label,val,fmt in [
 (3,"识别基准日",AS_OF,"yyyy-mm-dd"),(4,"统计窗口起点",W_START,"yyyy-mm-dd"),(5,"统计窗口止点",W_END,"yyyy-mm-dd"),
 (6,"统计窗口天数",("=B5-B4+1",(W_END-W_START).days+1),INT),(7,"O1金额阈值",float(AMT_HI),NUM2),(8,"O2单价阈值",float(PRICE_HI),NUM2),
 (9,"O3/O4金额阈值",float(AMT_MID),NUM2),(10,"C2笔数阈值",C_COUNT,INT),(11,"C1退款率阈值",float(C_RATE),PCT6),(12,"C3占比阈值",float(C_REASON),PCT6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
ws.cell(15,1,"识别结果总览").font=TF; ws.merge_cells("A15:H15")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,16,j,h,bold=True,fill=HDR)
OV="'识别结论总览'!"
JP="'规则判定复算'!"; CP="'客户多维识别'!"; BP="'边界案例核验'!"
overview=[
 ["退款记录总数",("=COUNTA('规则判定复算'!A4:A67)",64),"附件03全部记录"],
 ["有效退款单数",("=SUM('规则判定复算'!L4:L67)",59),"已完成且窗口内"],
 ["窗口外排除数",('=COUNTIF(\'规则判定复算\'!S4:S67,"窗口外排除")',2),"申请日期越界"],
 ["状态排除数",('=COUNTIF(\'规则判定复算\'!S4:S67,"状态排除")',3),"撤销/拒绝/处理中"],
 ["异常退款单数",("=SUM('规则判定复算'!R4:R67)",12),"至少命中1个单笔信号"],
 ["单笔信号命中总次数",("=SUM('规则判定复算'!Q4:Q67)",19),"O1~O4命中次数合计"],
 ["O1高额命中",('=COUNTIF(\'规则判定复算\'!M4:M67,1)',3),"金额≥500.00元"],
 ["O2高价仅退款命中",('=COUNTIF(\'规则判定复算\'!N4:N67,1)',8),"仅退款且单价≥200.00元"],
 ["O3无理由高额命中",('=COUNTIF(\'规则判定复算\'!O4:O67,1)',7),"无理由且金额≥300.00元"],
 ["O4部分退款高额命中",('=COUNTIF(\'规则判定复算\'!P4:P67,1)',1),"部分退款且实退≥300.00元"],
 ["客户总数",("=COUNTA('客户多维识别'!A4:A23)",20),"附件02全部客户"],
 ["客户信号命中总次数",("=SUM('客户多维识别'!N4:N23)",14),"C1~C3命中次数合计"],
 ["C1退款率命中",('=COUNTIF(\'客户多维识别\'!K4:K23,1)',4),"退款率≥30%"],
 ["C2笔数命中",('=COUNTIF(\'客户多维识别\'!L4:L23,1)',3),"有效退款≥6笔"],
 ["C3无理由占比命中",('=COUNTIF(\'客户多维识别\'!M4:M23,1)',7),"占比≥40%"],
 ["有命中客户数",("=20-COUNTIF('客户多维识别'!N4:N23,0)",10),"命中数≥1的客户"],
 ["暂停退款通道",('=COUNTIF(\'客户多维识别\'!P4:P23,"暂停退款通道")',4),"处置等级一"],
 ["人工审核限流",('=COUNTIF(\'客户多维识别\'!P4:P23,"人工审核限流")',6),"处置等级二"],
 ["纳入观察名单",('=COUNTIF(\'客户多维识别\'!P4:P23,"纳入观察名单")',2),"处置等级三"],
 ["正常",('=COUNTIF(\'客户多维识别\'!P4:P23,"正常")',8),"处置等级四"],
 ["处置客户合计",("=SUM(B33:B36)",20),"四级互斥合计"],
 ["有效退款金额合计",("=SUMIFS('规则判定复算'!F4:F67,'规则判定复算'!L4:L67,1)",float(REFUND_TOTAL)),"仅有效退款"],
 ["窗口销售金额合计",("=SUM('客户多维识别'!E4:E23)",float(SALES_TOTAL)),"附件02销售合计"],
 ["整体退款率",("=B38/MAX(B39,1)",float(REFUND_TOTAL)/float(SALES_TOTAL)),"有效退款/销售"],
 ["边界案例总数",("=COUNTA('边界案例核验'!A4:A18)",15),"逐案核验"],
 ["边界-计入",('=COUNTIF(\'边界案例核验\'!F4:F18,"计入")',8),"规则命中或有效计入"],
 ["边界-不计入",('=COUNTIF(\'边界案例核验\'!F4:F18,"不计入")',6),"不命中或排除"],
 ["边界-待核验",('=COUNTIF(\'边界案例核验\'!F4:F18,"待核验")',1),"处理中待复核"],
 ["边界合计",("=SUM(B42:B44)",15),"三类互斥合计"],
]
for i,row in enumerate(overview,17):
    for j,v in enumerate(row,1):
        put(ws,i,j,v,fmt=PCT6 if i==40 and j==2 else NUM2 if i in (38,39) and j==2 else INT if j==2 else None)
autowidth(ws,[26,14,64]); wrap_all(ws,1)

# Sheet 规则判定复算
ws=wb.create_sheet("规则判定复算")
oh=["退款单号","客户ID","渠道","商品类目","商品单价","退款金额","退款类型","退款原因","申请日期","状态","是否部分退款","有效标记","O1高额退款","O2高价仅退款","O3无理由高额","O4部分退款高额","信号命中数","异常单标记","排除原因"]
ws.cell(1,1,f"{ENTITY} · 64条退款申请单笔级规则判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(oh))
for j,h in enumerate(oh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,o in enumerate(ORDERS):
    r=4+i
    vals=[o["rid"],o["cid"],o["channel"],o["cat"],float(o["price"]),float(o["amount"]),o["rtype"],o["reason"],o["date"],o["status"],o["partial"],
      (f"=IF(AND(J{r}=\"已完成\",I{r}>={OV}$B$4,I{r}<={OV}$B$5),1,0)",int(o["effective"])),
      (f"=IF(AND(L{r}=1,F{r}>={OV}$B$7),1,0)",int(o["o1"])),
      (f"=IF(AND(L{r}=1,G{r}=\"仅退款\",E{r}>={OV}$B$8),1,0)",int(o["o2"])),
      (f"=IF(AND(L{r}=1,H{r}=\"无理由退款\",F{r}>={OV}$B$9),1,0)",int(o["o3"])),
      (f"=IF(AND(L{r}=1,K{r}=\"是\",F{r}>={OV}$B$9),1,0)",int(o["o4"])),
      (f"=SUM(M{r}:P{r})",o["hits"]),
      (f"=IF(Q{r}>0,1,0)",o["abnormal"]),
      (f"=IF(L{r}=1,\"计入\",IF(OR(I{r}<{OV}$B$4,I{r}>{OV}$B$5),\"窗口外排除\",\"状态排除\"))",o["exclude"])]
    fmts={5:NUM2,6:NUM2,9:"yyyy-mm-dd",12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,70,1,"台账闭合校验",bold=True); ws.merge_cells("A70:S70")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,71,j,h,bold=True,fill=HDR)
ochecks=[
 ("记录总数","=COUNTA(A4:A67)",64,"=64",64,"全部退款记录"),
 ("有效计入","=SUM(L4:L67)",59,"=59",59,"已完成且窗口内"),
 ("窗口外排除",'=COUNTIF(S4:S67,"窗口外排除")',2,"=2",2,"申请日期越界"),
 ("状态排除",'=COUNTIF(S4:S67,"状态排除")',3,"=3",3,"撤销/拒绝/处理中"),
 ("异常退款单","=SUM(R4:R67)",12,"=12",12,"至少命中1个信号"),
 ("信号命中合计","=SUM(Q4:Q67)",19,"=19",19,"O1~O4命中次数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(ochecks,72):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,10,12,12,12,12,14,14,12,14,10,12,14,14,16,10,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"
# Sheet 客户多维识别
ws=wb.create_sheet("客户多维识别")
ch_=["客户ID","客户昵称","主渠道","窗口订单数","窗口销售金额","有效退款笔数","退款金额合计","无理由退款金额","退款率","无理由占比","C1退款率","C2笔数","C3无理由占比","客户命中数","异常单数","处置等级","处置动作","主责岗位","复核时限"]
ws.cell(1,1,f"{ENTITY} · 20名客户级多维识别与处置分级").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch_))
for j,h in enumerate(ch_,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'核验说明'!$A$17:$F$36"
for i,c in enumerate(CVALUES):
    r=4+i; crow=CUST_ROW[c["id"]]
    exp_rate=float(c["refund_total"])/float(c["sales"])
    exp_ratio=float(c["reasonless_total"])/max(float(c["refund_total"]),1.0)
    vals=[c["id"],
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},2,FALSE),\"\")",c["name"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},3,FALSE),\"\")",c["channel"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},4,FALSE),0)",c["order_count"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},5,FALSE),0)",float(c["sales"])),
      (f"=COUNTIFS({JP}$B$4:$B$67,A{r},{JP}$L$4:$L$67,1)",c["refund_count"]),
      (f"=SUMIFS({JP}$F$4:$F$67,{JP}$B$4:$B$67,A{r},{JP}$L$4:$L$67,1)",float(c["refund_total"])),
      (f"=SUMIFS({JP}$F$4:$F$67,{JP}$B$4:$B$67,A{r},{JP}$L$4:$L$67,1,{JP}$H$4:$H$67,\"无理由退款\")",float(c["reasonless_total"])),
      (f"=G{r}/MAX(E{r},1)",exp_rate),
      (f"=H{r}/MAX(G{r},1)",exp_ratio),
      (f"=IF(I{r}>={OV}$B$11,1,0)",int(c["c1"])),
      (f"=IF(F{r}>={OV}$B$10,1,0)",int(c["c2"])),
      (f"=IF(J{r}>={OV}$B$12,1,0)",int(c["c3"])),
      (f"=SUM(K{r}:M{r})",c["nc"]),
      (f"=SUMIFS({JP}$R$4:$R$67,{JP}$B$4:$B$67,A{r})",c["no"]),
      (f"=IF(OR(N{r}>=2,O{r}>=4),\"暂停退款通道\",IF(OR(N{r}=1,O{r}>=2),\"人工审核限流\",IF(O{r}=1,\"纳入观察名单\",\"正常\")))",c["disp"]),
      (f"=IF(P{r}=\"暂停退款通道\",\"{DISP_ACTION['暂停退款通道']}\",IF(P{r}=\"人工审核限流\",\"{DISP_ACTION['人工审核限流']}\",IF(P{r}=\"纳入观察名单\",\"{DISP_ACTION['纳入观察名单']}\",\"{DISP_ACTION['正常']}\")))",DISP_ACTION[c["disp"]]),
      (f"=IF(P{r}=\"暂停退款通道\",\"风控专员\",IF(P{r}=\"人工审核限流\",\"退款运营\",IF(P{r}=\"纳入观察名单\",\"客服主管\",\"—\")))",DISP_OWNER[c["disp"]]),
      (f"=IF(P{r}=\"暂停退款通道\",\"24小时\",IF(P{r}=\"人工审核限流\",\"48小时\",IF(P{r}=\"纳入观察名单\",\"7天\",\"常规监控\")))",DISP_SLA[c["disp"]])]
    fmts={4:INT,5:NUM2,6:INT,7:NUM2,8:NUM2,9:PCT6,10:PCT6,11:INT,12:INT,13:INT,14:INT,15:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,26,1,"客户级校验",bold=True); ws.merge_cells("A26:J26")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
cchecks=[
 ("客户总数","=COUNTA(A4:A23)",20,"=20",20,"附件02全部客户"),
 ("命中客户数","=20-COUNTIF(N4:N23,0)",10,"=10",10,"命中数≥1"),
 ("异常单合计","=SUM(O4:O23)",12,"=12",12,"客户异常单数合计=异常单清单12笔"),
 ("命中次数合计","=SUM(N4:N23)",14,"=14",14,"C1~C3命中次数"),
 ("处置分布合计",'=COUNTIF(P4:P23,"暂停退款通道")+COUNTIF(P4:P23,"人工审核限流")+COUNTIF(P4:P23,"纳入观察名单")+COUNTIF(P4:P23,"正常")',20,"=20",20,"四级互斥"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,14,10,12,14,12,14,14,10,10,10,10,14,10,10,14,64,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 处置分级归并
ws=wb.create_sheet("处置分级归并")
ws.cell(1,1,f"{ENTITY} · 处置分级归并与执行队列").font=TF; ws.merge_cells("A1:J1")
put(ws,3,1,"处置分级规则",bold=True); ws.merge_cells("A3:J3")
for j,h in enumerate(["处置等级","判定规则","处置动作","主责岗位","复核时限"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,s in enumerate(DISP_ORDER):
    rule={"暂停退款通道":"客户命中数≥2 或 异常单≥4笔","人工审核限流":"客户命中数=1 或 异常单2~3笔","纳入观察名单":"客户命中数=0 且 异常单=1笔","正常":"客户命中数=0 且 异常单=0笔"}[s]
    for j,v in enumerate([s,rule,DISP_ACTION[s],DISP_OWNER[s],DISP_SLA[s]],1): put(ws,5+i,j,v)
put(ws,10,1,"客户处置归并明细",bold=True); ws.merge_cells("A10:J10")
for j,h in enumerate(["客户ID","昵称","主渠道","客户命中数","异常单数","退款率","处置等级","处置动作","主责岗位","复核时限"],1): put(ws,11,j,h,bold=True,fill=HDR)
for i,c in enumerate(CVALUES):
    sr=4+i; dr=12+i
    vals=[(f"={CP}A{sr}",c["id"]),(f"={CP}B{sr}",c["name"]),(f"={CP}C{sr}",c["channel"]),
      (f"={CP}N{sr}",c["nc"]),(f"={CP}O{sr}",c["no"]),(f"={CP}I{sr}",exp_rate if False else float(c["refund_total"])/float(c["sales"])),
      (f"={CP}P{sr}",c["disp"]),(f"={CP}Q{sr}",DISP_ACTION[c["disp"]]),(f"={CP}R{sr}",DISP_OWNER[c["disp"]]),(f"={CP}S{sr}",DISP_SLA[c["disp"]])]
    for j,v in enumerate(vals,1): put(ws,dr,j,v,fmt=PCT6 if j==6 else INT if j in (4,5) else None)
put(ws,33,1,"分级统计",bold=True); ws.merge_cells("A33:F33")
for j,h in enumerate(["处置等级","客户数","占比","处置动作","主责岗位","复核时限"],1): put(ws,34,j,h,bold=True,fill=HDR)
for i,s in enumerate(DISP_ORDER):
    r=35+i; cnt=DISP_CNT[s]
    vals=[s,(f"=COUNTIF({CP}$P$4:$P$23,A{r})",cnt),(f"=B{r}/20",cnt/20),DISP_ACTION[s],DISP_OWNER[s],DISP_SLA[s]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,39,1,"合计",bold=True); put(ws,39,2,("=SUM(B35:B38)",20),fmt=INT,bold=True); put(ws,39,3,("=SUM(C35:C38)",1.0),fmt=PCT6,bold=True)
put(ws,41,1,"归并校验",bold=True); ws.merge_cells("A41:F41")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
dchecks=[
 ("客户总数","=COUNTA(A12:A31)",20,"=20",20,"处置归并覆盖全部客户"),
 ("处置分布合计","=B39",20,"=20",20,"四级互斥合计"),
 ("异常单合计","=SUM(E12:E31)",12,"=12",12,"客户异常单数合计=异常单清单"),
 ("客户命中合计","=SUM(D12:D31)",14,"=14",14,"C1~C3命中次数合计"),
 ("正常客户数",'=COUNTIF(G12:G31,"正常")',8,"=8",8,"无需处置客户"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(dchecks,43):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,16,10,16,12,12,14,64,12,12]); wrap_all(ws,1)
# Sheet 边界案例核验
ws=wb.create_sheet("边界案例核验")
bh=["案例ID","边界类型","核验对象","对象摘要","判定口径","核验结论","复核说明"]
ws.cell(1,1,f"{ENTITY} · 边界案例逐案核验（15案）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
BC_CHECK_COL={"O1":(JP,"M"),"O2":(JP,"N"),"O3":(JP,"O"),"O4":(JP,"P"),"C1":(CP,"K"),"C2":(CP,"L"),"C3":(CP,"M")}
BC_ORAL={"O1":"O1高额命中=1→计入","O2":"O2高价仅退款命中=1→计入","O3":"O3无理由高额命中=1→计入","O4":"O4部分退款高额命中=1→计入",
 "有效":"有效标记=1→计入","状态":"状态=处理中→待核验","C1":"C1退款率命中=1→计入","C2":"C2笔数命中=1→计入","C3":"C3占比命中=1→计入","笔数":"有效笔数=3且跨渠道→计入"}
def bc_obj_summary(kind,target):
    if kind=="订单":
        o=ORDER_BY_ID[target]
        return f"{o['channel']}/{o['cat']} 实退{float(o['amount']):.2f}元 {o['rtype']}/{o['reason']} {o['status']} {o['date'].isoformat()}"
    c=CUSTOMERS[target]
    return f"{c['name']} 有效退款{c['refund_count']}笔/{float(c['refund_total']):.2f}元 退款率{pct6(c['rate'])}"
for i,(bc_id,bc_type,kind,target,check,expected,note) in enumerate(BC_ROWS):
    r=4+i
    if kind=="订单":
        orow=ORDER_ROW[target]
        if check=="有效": fmla=f"=IF({JP}L{orow}=1,\"计入\",\"不计入\")"
        elif check=="状态": fmla=f"=IF({JP}J{orow}=\"处理中\",\"待核验\",IF({JP}L{orow}=1,\"计入\",\"不计入\"))"
        else:
            sheet,col=BC_CHECK_COL[check]; fmla=f"=IF({sheet}{col}{orow}=1,\"计入\",\"不计入\")"
        obj=f"订单{target}"
    else:
        crow=CUST_ROW[target]
        if check=="笔数": fmla=f"=IF({CP}F{crow}=3,\"计入\",\"不计入\")"
        else:
            sheet,col=BC_CHECK_COL[check]; fmla=f"=IF({sheet}{col}{crow}=1,\"计入\",\"不计入\")"
        obj=f"客户{target}"
    vals=[bc_id,bc_type,obj,bc_obj_summary(kind,target),BC_ORAL[check],(fmla,BC_VERDICTS[i]),note]
    for j,v in enumerate(vals,1): put(ws,r,j,v)
put(ws,21,1,"核验结论分布",bold=True); ws.merge_cells("A21:G21")
for j,h in enumerate(["结论","案例数","占比","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
for i,(v,lab) in enumerate([("计入","规则命中或有效计入"),("不计入","不命中或排除"),("待核验","处理中待复核")]):
    r=23+i; cnt=BC_VERDICTS.count(v)
    for j,val in enumerate([v,(f'=COUNTIF($F$4:$F$18,A{r})',cnt),(f'=B{r}/15',cnt/15),lab],1):
        put(ws,r,j,val,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,26,1,"合计",bold=True); put(ws,26,2,("=SUM(B23:B25)",15),fmt=INT,bold=True); put(ws,26,3,("=SUM(C23:C25)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,16,12,72,36,10,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet 结构化清单
ws=wb.create_sheet("结构化清单")
ws.cell(1,1,f"{ENTITY} · 异常退款识别结构化清单").font=TF; ws.merge_cells("A1:O1")
put(ws,3,1,"一、异常退款单清单（12笔，按退款单号排序）",bold=True); ws.merge_cells("A3:O3")
for j,h in enumerate(["退款单号","客户ID","渠道","商品类目","退款金额","退款类型","退款原因","申请日期","O1","O2","O3","O4","信号数","客户处置","命中信号"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,o in enumerate(sorted(ABN,key=lambda x:x["rid"])):
    r=5+i; orow=ORDER_ROW[o["rid"]]; crow=CUST_ROW[o["cid"]]
    sig="、".join(n for k,n,_d in SIGNAL_O if o[k])
    vals=[(f"={JP}A{orow}",o["rid"]),(f"={JP}B{orow}",o["cid"]),(f"={JP}C{orow}",o["channel"]),(f"={JP}D{orow}",o["cat"]),
      (f"={JP}F{orow}",float(o["amount"])),(f"={JP}G{orow}",o["rtype"]),(f"={JP}H{orow}",o["reason"]),(f"={JP}I{orow}",float(to_excel(o["date"]))),
      (f"={JP}M{orow}",int(o["o1"])),(f"={JP}N{orow}",int(o["o2"])),(f"={JP}O{orow}",int(o["o3"])),(f"={JP}P{orow}",int(o["o4"])),
      (f"={JP}Q{orow}",o["hits"]),(f"={CP}P{crow}",CUSTOMERS[o["cid"]]["disp"]),sig]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==5 else "yyyy-mm-dd" if j==8 else INT if j in (9,10,11,12,13) else None)
put(ws,18,1,"二、客户处置清单（12家非正常，另8家正常无需处置）",bold=True); ws.merge_cells("A18:K18")
for j,h in enumerate(["客户ID","昵称","主渠道","退款率","无理由占比","客户命中数","异常单数","处置等级","处置动作","主责岗位","复核时限"],1): put(ws,19,j,h,bold=True,fill=HDR)
non_normal=[c for c in CVALUES if c["disp"]!="正常"]
non_normal.sort(key=lambda c:(DISP_ORDER.index(c["disp"]),c["id"]))
for i,c in enumerate(non_normal):
    r=20+i; crow=CUST_ROW[c["id"]]
    exp_rate=float(c["refund_total"])/float(c["sales"]); exp_ratio=float(c["reasonless_total"])/max(float(c["refund_total"]),1.0)
    vals=[(f"={CP}A{crow}",c["id"]),(f"={CP}B{crow}",c["name"]),(f"={CP}C{crow}",c["channel"]),
      (f"={CP}I{crow}",exp_rate),(f"={CP}J{crow}",exp_ratio),(f"={CP}N{crow}",c["nc"]),(f"={CP}O{crow}",c["no"]),
      (f"={CP}P{crow}",c["disp"]),(f"={CP}Q{crow}",DISP_ACTION[c["disp"]]),(f"={CP}R{crow}",DISP_OWNER[c["disp"]]),(f"={CP}S{crow}",DISP_SLA[c["disp"]])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j in (4,5) else INT if j in (6,7) else None)
put(ws,33,1,"三、边界核验结论清单（15案）",bold=True); ws.merge_cells("A33:E33")
for j,h in enumerate(["案例ID","边界类型","核验对象","核验结论","复核说明"],1): put(ws,34,j,h,bold=True,fill=HDR)
for i,(bc_id,bc_type,kind,target,check,expected,note) in enumerate(BC_ROWS):
    r=35+i; brow=4+i
    kind_target=f"订单{target}" if kind=="订单" else f"客户{target}"
    vals=[(f"={BP}A{brow}",bc_id),(f"={BP}B{brow}",bc_type),(f"={BP}C{brow}",kind_target),
      (f"={BP}F{brow}",BC_VERDICTS[i]),(f"={BP}G{brow}",note)]
    for j,v in enumerate(vals,1): put(ws,r,j,v)
put(ws,51,1,"清单闭合",bold=True); ws.merge_cells("A51:E51")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果"],1): put(ws,52,j,h,bold=True,fill=HDR)
lchecks=[
 ("异常单清单笔数","=COUNTA(A5:A16)",12,"=12"),
 ("客户处置清单家数","=COUNTA(A20:A31)",12,"=12"),
 ("边界清单案例数","=COUNTA(A35:A49)",15,"=15"),
 ("处置清单异常单合计","=SUM(G20:G31)",12,"=12"),
]
for row,(name,lf,lv,rf) in enumerate(lchecks,53):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,int(rf[1:])),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,10,10,12,12,12,14,14,8,8,8,8,8,14,24]); wrap_all(ws,1); ws.freeze_panes="A4"
# Sheet 金额勾稽
ws=wb.create_sheet("金额勾稽")
ws.cell(1,1,f"{ENTITY} · 金额、渠道与类目勾稽").font=TF; ws.merge_cells("A1:F1")
put(ws,3,1,"渠道维度（有效退款金额与渠道退款率）",bold=True); ws.merge_cells("A3:F3")
for j,h in enumerate(["渠道","窗口销售金额","有效退款金额","渠道退款率","有效退款笔数","备注"],1): put(ws,4,j,h,bold=True,fill=HDR)
CH_RATE={ch:float(CH_REFUND[ch])/float(dict(CHANNEL_SALES)[ch]) for ch in CHANNELS}
CH_CNT={ch:sum(1 for o in EFF if o["channel"]==ch) for ch in CHANNELS}
for i,ch in enumerate(CHANNELS):
    r=5+i; sales=float(dict(CHANNEL_SALES)[ch])
    vals=[ch,
      (f"=IFERROR(VLOOKUP(A{r},'核验说明'!$A$40:$B$45,2,FALSE),0)",sales),
      (f"=SUMIFS({JP}$F$4:$F$67,{JP}$L$4:$L$67,1,{JP}$C$4:$C$67,A{r})",float(CH_REFUND[ch])),
      (f"=C{r}/MAX(B{r},1)",CH_RATE[ch]),
      (f"=COUNTIFS({JP}$C$4:$C$67,A{r},{JP}$L$4:$L$67,1)",CH_CNT[ch]),
      "全渠道退款归并至客户级统计"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (2,3) else PCT6 if j==4 else INT if j==5 else None)
put(ws,11,1,"合计",bold=True)
for j,(f_,v,fmt) in enumerate([("=SUM(B5:B10)",float(SALES_TOTAL),NUM2),("=SUM(C5:C10)",float(REFUND_TOTAL),NUM2),("=C11/MAX(B11,1)",float(REFUND_TOTAL)/float(SALES_TOTAL),PCT6),("=SUM(E5:E10)",59,INT)],2):
    put(ws,11,j,(f_,v),fmt=fmt,bold=True)
put(ws,13,1,"退款类型分布（有效口径）",bold=True); ws.merge_cells("A13:F13")
for j,h in enumerate(["退款类型","有效退款金额","占有效退款比重","有效笔数","备注"],1): put(ws,14,j,h,bold=True,fill=HDR)
for i,t in enumerate(RTYPES):
    r=15+i; amt=float(TY_REFUND[t]); cnt=sum(1 for o in EFF if o["rtype"]==t)
    vals=[t,(f"=SUMIFS({JP}$F$4:$F$67,{JP}$L$4:$L$67,1,{JP}$G$4:$G$67,\"{t}\")",amt),
      (f"=B{r}/$B$17",amt/float(REFUND_TOTAL)),(f"=COUNTIFS({JP}$G$4:$G$67,\"{t}\",{JP}$L$4:$L$67,1)",cnt),"退货退款含退货件；仅退款未退货"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==2 else PCT6 if j==3 else INT if j==4 else None)
put(ws,17,1,"合计",bold=True); put(ws,17,2,("=SUM(B15:B16)",float(REFUND_TOTAL)),fmt=NUM2,bold=True); put(ws,17,3,("=SUM(C15:C16)",1.0),fmt=PCT6,bold=True); put(ws,17,4,("=SUM(D15:D16)",59),fmt=INT,bold=True)
put(ws,19,1,"商品类目分布（有效口径）",bold=True); ws.merge_cells("A19:F19")
for j,h in enumerate(["商品类目","有效退款金额","占有效退款比重","有效笔数","备注"],1): put(ws,20,j,h,bold=True,fill=HDR)
for i,t in enumerate(CATEGORIES):
    r=21+i; amt=float(CAT_REFUND[t]); cnt=sum(1 for o in EFF if o["cat"]==t)
    vals=[t,(f"=SUMIFS({JP}$F$4:$F$67,{JP}$L$4:$L$67,1,{JP}$D$4:$D$67,\"{t}\")",amt),
      (f"=B{r}/$B$28",amt/float(REFUND_TOTAL)),(f"=COUNTIFS({JP}$D$4:$D$67,\"{t}\",{JP}$L$4:$L$67,1)",cnt),"母婴快消主要类目"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==2 else PCT6 if j==3 else INT if j==4 else None)
put(ws,28,1,"合计",bold=True); put(ws,28,2,("=SUM(B21:B27)",float(REFUND_TOTAL)),fmt=NUM2,bold=True); put(ws,28,3,("=SUM(C21:C27)",1.0),fmt=PCT6,bold=True); put(ws,28,4,("=SUM(D21:D27)",59),fmt=INT,bold=True)
put(ws,30,1,"状态分布（全部记录口径）",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["状态","记录数","占全部记录比重","备注"],1): put(ws,31,j,h,bold=True,fill=HDR)
for i,s in enumerate(["已完成","已撤销","处理中","已拒绝"]):
    r=32+i; cnt=STATUS_CNT[s]
    vals=[s,(f"=COUNTIF({JP}$J$4:$J$67,A{r})",cnt),(f"=B{r}/$B$36",cnt/64),"已完成含窗口外2条；有效口径另计"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if False else PCT6 if j==3 else INT if j==2 else None)
put(ws,36,1,"合计",bold=True); put(ws,36,2,("=SUM(B32:B35)",64),fmt=INT,bold=True); put(ws,36,3,("=SUM(C32:C35)",1.0),fmt=PCT6,bold=True)
put(ws,38,1,"勾稽校验",bold=True); ws.merge_cells("A38:F38")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,39,j,h,bold=True,fill=HDR)
RATE_ALL=float(REFUND_TOTAL)/float(SALES_TOTAL)
mchecks=[
 ("渠道销售合计=客户销售合计","=B11",float(SALES_TOTAL),"=SUM('客户多维识别'!E4:E23)",float(SALES_TOTAL),"附件04六渠道合计=附件02客户销售合计"),
 ("渠道退款合计=有效退款总额","=C11",float(REFUND_TOTAL),"=SUMIFS('规则判定复算'!F4:F67,'规则判定复算'!L4:L67,1)",float(REFUND_TOTAL),"六渠道分项=有效退款总额"),
 ("类型分项闭合","=B17",float(REFUND_TOTAL),"=C11",float(REFUND_TOTAL),"退货退款+仅退款=有效退款总额"),
 ("类目分项闭合","=B28",float(REFUND_TOTAL),"=C11",float(REFUND_TOTAL),"七类目分项=有效退款总额"),
 ("状态记录闭合","=B36",64,"=COUNTA('规则判定复算'!A4:A67)",64,"四状态合计=全部记录64条"),
 ("渠道退款率复核","=D11",RATE_ALL,"=C11/MAX(B11,1)",RATE_ALL,"整体退款率两种算法一致"),
 ("有效笔数闭合","=E11",59,"=SUM('规则判定复算'!L4:L67)",59,"渠道笔数合计=有效退款单数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(mchecks,40):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[16,14,14,14,10,56]); wrap_all(ws,1)

# Sheet 核验说明
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("统计窗口",f"{W_START.isoformat()}至{W_END.isoformat()}共{(W_END-W_START).days+1}天（含首尾），识别基准日{AS_OF.isoformat()}；窗口与信号判定均以申请日期为准"),
 ("有效口径","仅状态=已完成且申请日期在窗口内的退款计入；已撤销/已拒绝不计入，处理中列入待核验"),
 ("单笔信号","O1金额≥500.00、O2仅退款且单价≥200.00、O3无理由且金额≥300.00、O4部分退款且实退≥300.00；阈值含等于，多信号可叠加"),
 ("客户信号","C1退款率≥30%、C2有效笔数≥6、C3无理由占比≥40%；占比分母为0按0处理"),
 ("处置归并","客户命中数≥2或异常单≥4为暂停退款通道；命中1或异常单2~3为人工审核限流；异常单1为纳入观察；其余正常；四级互斥"),
 ("金额口径","全部金额人民币元，Decimal+ROUND_HALF_UP保留2位；部分退款按实退金额判定"),
 ("百分比口径","比值保留6位小数（0.000000%）；分母为0按0处理"),
 ("边界核验","阈值等值/窗口首尾/窗口外/非常规状态/部分退款口径/跨渠道归并/零分母共7类逐案复核"),
 ("统计闭合","64条=有效59+窗口外2+状态排除3；20客户四级处置合计；金额勾稽差=0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"客户主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:F15")
for j,h in enumerate(["客户ID","昵称","主渠道","窗口订单数","窗口销售金额","历史标记"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,c in enumerate(CVALUES):
    r=17+i
    for j,v in enumerate([c["id"],c["name"],c["channel"],c["order_count"],float(c["sales"]),c["history"]],1):
        put(ws,r,j,v,fmt=INT if j==4 else NUM2 if j==5 else None)
ws.cell(38,1,"渠道销售快照（附件04只读镜像）").font=TF; ws.merge_cells("A38:B38")
for j,h in enumerate(["渠道","窗口销售金额"],1): put(ws,39,j,h,bold=True,fill=HDR)
for i,(ch,s) in enumerate(CHANNEL_SALES):
    put(ws,40+i,1,ch); put(ws,40+i,2,float(s),fmt=NUM2)
ws.cell(47,1,"处置规则快照").font=TF; ws.merge_cells("A47:E47")
for j,h in enumerate(["处置等级","判定规则","处置动作","主责岗位","复核时限"],1): put(ws,48,j,h,bold=True,fill=HDR)
for i,s in enumerate(DISP_ORDER):
    rule={"暂停退款通道":"客户命中数≥2 或 异常单≥4笔","人工审核限流":"客户命中数=1 或 异常单2~3笔","纳入观察名单":"客户命中数=0 且 异常单=1笔","正常":"客户命中数=0 且 异常单=0笔"}[s]
    for j,v in enumerate([s,rule,DISP_ACTION[s],DISP_OWNER[s],DISP_SLA[s]],1): put(ws,49+i,j,v)
ws.cell(54,1,"信号规则快照").font=TF; ws.merge_cells("A54:C54")
for j,h in enumerate(["信号","名称","判定口径"],1): put(ws,55,j,h,bold=True,fill=HDR)
sig_rows=[[k,n,d] for k,n,d in SIGNAL_O]+[[k,n,d] for k,n,d in SIGNAL_C]
for i,rowv in enumerate(sig_rows):
    for j,v in enumerate(rowv,1): put(ws,56+i,j,v)
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14,14,14,14,14,14]); wrap_all(ws,1)
# ---------- save & independent readback ----------
name="全渠道异常退款识别与处置分级报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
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
detail=wv["客户多维识别"]
for idx,c in enumerate(CVALUES,4):
    nc=detail.cell(idx,14).value; no=detail.cell(idx,15).value
    expected="暂停退款通道" if nc>=2 or no>=4 else "人工审核限流" if nc==1 or no>=2 else "纳入观察名单" if no==1 else "正常"
    assert expected==detail.cell(idx,16).value,(idx,expected,detail.cell(idx,16).value)
for sname,rows in [("规则判定复算",range(72,78)),("客户多维识别",range(28,33)),("处置分级归并",range(43,48)),("结构化清单",range(53,57)),("金额勾稽",range(40,47))]:
    assert all(wv[sname].cell(r,5).value=="通过" for r in rows),(sname,[wv[sname].cell(r,5).value for r in rows])
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached+=1
assert cached==formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={s:"、".join(c["id"] for c in CVALUES if c["disp"]==s) for s in DISP_ORDER}
BC_CNT=Counter(BC_VERDICTS)
RATE_ALL=float(REFUND_TOTAL)/float(SALES_TOTAL)
CH_TXT="；".join(f"{ch}{float(CH_REFUND[ch]):.2f}元" for ch,_s in CHANNEL_SALES)
TY_TXT="、".join(f"{t}{float(TY_REFUND[t]):.2f}元" for t in RTYPES)
CAT_TXT="、".join(f"{t}{float(CAT_REFUND[t]):.2f}元" for t in CATEGORIES)
TODAY=date.today().isoformat()

stats_core={
 "order_total":len(ORDERS),"effective_orders":len(EFF),"window_excluded":len(WIN_EX),"status_excluded":len(STA_EX),
 "window_excluded_ids":[o["rid"] for o in WIN_EX],"status_excluded_ids":[o["rid"] for o in STA_EX],
 "abnormal_orders":len(ABN),"abnormal_order_ids":[o["rid"] for o in sorted(ABN,key=lambda x:x["rid"])],
 "order_signal_hits":{k:SIG_TOT[k] for k,_n,_d in SIGNAL_O},"order_signal_hit_total":sum(SIG_TOT.values()),
 "customer_total":len(CVALUES),"hit_customers":sum(1 for c in CVALUES if c["nc"]>=1),
 "hit_customer_ids":[c["id"] for c in CVALUES if c["nc"]>=1],
 "customer_signal_hits":{k:C_SIG[k] for k,_n,_d in SIGNAL_C},"customer_signal_hit_total":sum(C_SIG.values()),
 "disposition_counts":{s:DISP_CNT[s] for s in DISP_ORDER},
 "disposition_ids":{s:(ids_text[s] if ids_text[s] else "无") for s in DISP_ORDER},
 "refund_total":float(REFUND_TOTAL),"sales_total":float(SALES_TOTAL),"refund_rate":RATE_ALL,
 "channel_refund":{k:float(v) for k,v in CH_REFUND.items()},
 "type_refund":{k:float(v) for k,v in TY_REFUND.items()},
 "category_refund":{k:float(v) for k,v in CAT_REFUND.items()},
 "status_counts":{k:STATUS_CNT[k] for k in ["已完成","已撤销","处理中","已拒绝"]},
 "all_record_amount":float(ALL_AMOUNT),
 "boundary_total":len(BC_ROWS),"boundary_verdicts":{k:BC_CNT[k] for k in ["计入","不计入","待核验"]},
 "boundary_pending_id":"R-043",
 "closure_differences":{
  "order_partition":len(EFF)+len(WIN_EX)+len(STA_EX)-len(ORDERS),
  "channel_refund_sum":float(sum(CH_REFUND.values())-REFUND_TOTAL),
  "type_refund_sum":float(sum(TY_REFUND.values())-REFUND_TOTAL),
  "category_refund_sum":float(sum(CAT_REFUND.values())-REFUND_TOTAL),
  "customer_disposition_sum":sum(DISP_CNT.values())-len(CVALUES),
  "boundary_verdict_sum":sum(BC_CNT.values())-len(BC_ROWS),
  "channel_sales_vs_customer_sales":float(CH_SALES_TOTAL-SALES_TOTAL),
 },
}

prompt=f"""你是{COMPANY}的退款风控专员。公司为母婴快消品牌{ENTITY}，需要对2026-08-01至2026-10-29期间全渠道（天猫/京东/抖音/小红书/拼多多/淘宝）退款申请开展异常退款行为识别，输出《全渠道异常退款识别与处置分级报告.xlsx》，供风控专员处置、退款运营审核、客服主管观察与法务合规复核使用。

现提供：附件01异常退款识别任务书与规则（统计窗口、单笔/客户两级信号阈值、处置分级矩阵）；附件02客户档案与经营台账（20名客户、主渠道、窗口订单数与销售金额、历史标记）；附件03退款申请明细台账（64条退款申请，含渠道/类目/单价/金额/类型/原因/日期/状态/部分退款标记）；附件04渠道销售金额台账（6渠道窗口销售金额）；附件05处置矩阵与边界核验口径（四级处置动作/主责岗位/SLA与15个边界案例）。

请完成：①按规则对64条退款申请逐笔判定有效口径与O1~O4单笔信号，归集窗口外与状态排除；②按客户汇总有效退款笔数、退款金额与无理由退款金额，复算退款率和无理由占比，判定C1~C3客户级信号；③按命中数与异常单数将20名客户归并为暂停退款通道/人工审核限流/纳入观察名单/正常四级处置；④对15个边界案例逐案核验并给出计入/不计入/待核验结论；⑤输出三张结构化清单与金额勾稽，渠道/类型/类目/状态分项与合计、客户与渠道销售、处置与边界计数必须闭合，所有数字可由附件独立复算。

注意：本题识别异常退款行为并给出处置分级，不执行实际冻结、扣款或法律处置。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；64条记录、20名客户、15个边界案例的计数必须闭合。"""

steps=[
 "锁定口径：统计窗口2026-08-01至2026-10-29（含首尾90天），识别基准日2026-10-31；O1金额≥500.00、O2仅退款且单价≥200.00、O3无理由且金额≥300.00、O4部分退款且实退≥300.00，C1退款率≥30%、C2有效笔数≥6、C3无理由占比≥40%，阈值均含等于。",
 "单笔规则判定：对64条退款申请逐笔判定有效标记（已完成且窗口内）与O1~O4命中，归集窗口外排除与状态排除，汇总异常退款单与信号命中次数。",
 "客户多维识别：按客户汇总有效退款笔数、退款金额、无理由退款金额，复算退款率=退款/销售与无理由占比=无理由/退款合计（分母为0按0处理），判定C1~C3。",
 "处置分级归并：按客户命中数与异常单数归并四级处置——命中≥2或异常单≥4暂停退款通道、命中=1或异常单2~3人工审核限流、异常单=1纳入观察名单、其余正常，四级互斥。",
 "边界案例核验：对15个边界案例逐案复核阈值等值、窗口首尾、窗口外、撤销/拒绝/处理中、部分退款实退口径、跨渠道归并与零分母，给出计入/不计入/待核验结论。",
 "结构化输出与勾稽：输出异常退款单清单、客户处置清单、边界核验结论清单与8表报告；渠道/类型/类目/状态分项与合计、客户销售与渠道销售、处置与边界计数全部闭合，勾稽差为0。",
]

golden=f"""《全渠道异常退款识别与处置分级报告》目标结论
（{ENTITY} · 识别窗口2026-08-01至2026-10-29 · 基准日2026-10-31）

一、规则判定
64条退款申请中，59条计入有效口径（状态=已完成且申请日期在窗口内），2条窗口外排除（R-040/R-041）、3条状态排除（已撤销R-042、处理中R-043、已拒绝R-044）。单笔信号命中合计19次：O1高额退款3、O2高价仅退款8、O3无理由高额7、O4部分退款高额1，归并异常退款单12笔。

二、客户多维识别
20名客户中10名命中至少1个客户级信号，客户信号命中合计14次（C1退款率4、C2笔数3、C3无理由占比7）。处置分级四级互斥：暂停退款通道4家（{ids_text['暂停退款通道']}）、人工审核限流6家（{ids_text['人工审核限流']}）、纳入观察名单2家（{ids_text['纳入观察名单']}）、正常8家（{ids_text['正常']}）。

三、金额与勾稽
有效退款金额合计{float(REFUND_TOTAL):.2f}元，窗口销售金额合计{float(SALES_TOTAL):.2f}元，整体退款率{pct6(RATE_ALL)}。渠道维度有效退款：{CH_TXT}；类型维度：{TY_TXT}；类目维度：{CAT_TXT}。渠道/类型/类目/状态四维分项与合计、客户销售与渠道销售勾稽差全部为0。

四、边界核验
15个边界案例逐案复核：计入8、不计入6、待核验1，覆盖阈值等值、窗口首尾、窗口外、非常规状态、部分退款口径、跨渠道归并与零分母7类情形；处理中订单R-043列入待核验。

五、交付要求
交付物含8张工作表，全部使用真实Excel公式并注入OOXML缓存，回读零误差；三张结构化清单分别列示12笔异常退款单、12家非正常客户处置与15个边界核验结论，全部字段可由附件独立复算。"""

rubrics=[
 ["单笔级规则判定完整且口径正确","64条退款申请须逐笔判定有效标记与O1~O4命中；有效59条、窗口外排除2条、状态排除3条；O1=3、O2=8、O3=7、O4=1，信号命中合计19次","单笔判定是客户识别与处置分级的事实基础，阈值含等于、多信号可叠加","附件01规则、附件03退款明细、交付物规则判定复算","记录64/有效59/排除5；信号命中19次，容差±0","允许调整列顺序或拆分复核表，但每笔判定、排除原因与命中标记必须可追溯","漏判有效口径、把窗口外或已撤销计入、阈值用大于而非大于等于——规则判定失败"],
 ["异常单归并与信号统计正确","至少命中1个单笔信号的异常退款单须归并为12笔；O1~O4命中次数合计19次且各信号计数正确","异常单数是处置分级的分母依据，归并口径影响暂停/限流/观察分级","交付物规则判定复算、识别结论总览","异常单12笔、命中19次，容差±0","允许按信号组合细分异常类型，但异常单定义（命中≥1信号）不得改变","把命中次数当异常单数、漏掉多信号叠加或把不命中单列入——归并错误"],
 ["客户级多维识别复算正确","20名客户须完成C1退款率、C2有效笔数、C3无理由占比三维判定；命中合计14次（C1=4、C2=3、C3=7），命中客户10名","客户级信号决定处置等级，分母与占比口径直接影响结论","附件02客户档案、交付物客户多维识别","客户20名、命中14次、命中客户10名，容差±0","允许增加客户分群或风险评分，但三信号阈值与分母口径不得改变","退款率分母用退款金额、无理由占比分母为0未守卫、漏算跨渠道归并——识别错误"],
 ["处置分级归并互斥且正确","四级处置须互斥归并：暂停退款通道4家、人工审核限流6家、纳入观察名单2家、正常8家，合计20家","处置分级是报告的执行出口，级间规则重叠会导致重复处置","附件05处置矩阵、交付物处置分级归并","四级计数4/6/2/8，合计20，容差±0","允许调整处置动作文案，但判定规则（命中数/异常单数阈值）与互斥性不得改变","先判处置再倒推信号、四级口径重叠或漏掉观察名单层级——分级失败"],
 ["边界案例逐案核验正确","15个边界案例须逐案给出计入/不计入/待核验结论：计入8、不计入6、待核验1","边界案例检验阈值等值、窗口边界与非常规状态的口径一致性","附件05边界口径、交付物边界案例核验","三类计数8/6/1，合计15，容差±0","允许合并同类案例说明，但每案结论与判定依据必须保留","把处理中当计入或排除、窗口外误计、部分退款按标价而非实退判定——核验失败"],
 ["金额与比率勾稽闭合","有效退款合计15450.50元、窗口销售合计78000.00元、整体退款率19.808333%；渠道/类型/类目/状态分项与合计、客户与渠道销售勾稽差全部为0","金额与计数闭合是报告可信度的硬指标，差异非零说明口径不一致","交付物金额勾稽、识别结论总览","金额容差±0.01元、比率6位小数、勾稽差=0","允许增加账龄或环比分析，但分项合计与总额必须闭合","只报合计不分项、用浮点累计产生尾差、退款率分母错误——勾稽失败"],
 ["结构化清单完整可追溯","须输出异常退款单清单12笔、客户处置清单12家、边界核验结论清单15案，字段与源台账一致","清单是处置执行的直接输入，缺字段将无法下发工单","交付物结构化清单、三张清单闭合校验","清单计数12/12/15，字段完整，容差±0","允许调整列顺序或增加备注列，但退款单号/客户ID/结论字段必须齐全","清单缺行、字段与附件不一致、把正常客户混入处置清单——清单失败"],
 ["交付物结构与公式质量达标","报告须含8张工作表，全部使用真实Excel公式并带OOXML缓存，回读零误差、公式语义复算一致","公式化交付保证复核人员可独立复算，缓存缺失会导致打开即空值","deliverables/全渠道异常退款识别与处置分级报告.xlsx","工作表8张、公式数与缓存数一致、回读误差0","允许调整sheet顺序或增加辅助列，但不得用静态数值替代公式","大量硬编码结果、缺缓存、公式引用错误区域——交付质量失败"],
 ["口径一致性与审计追踪完整","阈值、窗口、有效口径、处置规则与数据快照须在核验说明中留痕；附件与交付物口径一致、附件不泄露结果数值","口径留痕是复核与争议处理的依据，前后口径漂移会导致结论不可复算","核验说明sheet、五份附件","口径条目齐全、快照一致、附件无结果数值泄露","允许精简说明文字，但阈值/窗口/处置规则/快照四类留痕不得省略","说明表缺失、附件预写结论数值、前后口径不一致——审计失败"],
 ["异常退款治理洞察与处置建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处置4家暂停退款通道客户、跟进R-043处理中待核验、针对O2高价仅退款8次命中建立单价阈值预警、或对10名命中客户做30天观察","加分项考察把识别底稿转化为风控运营决策的能力","交付物识别结论总览、处置分级归并、结构化清单","建议必须引用具体客户/订单/金额/比例，不得为空泛表述","允许其他等价洞察，如按渠道退款率分层或复盘部分退款口径","只复述结论、无数据支撑或建议与处置分级脱节——加分项不成立"],
]

spec={
 "tid":TID,"s2":"零售损耗与防损工作流","s3":"识别异常退款行为","industry":"零售电商","meta_hit":True,
 "skill_desc":"零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。",
 "roles":"风控专员、退款运营、客服主管、数据分析师、法务专员",
 "ability_options":"异常退款规则判定 ||| 客户级与单笔级多维识别 ||| 处置分级归并 ||| 边界案例核验 ||| 结构化清单输出",
 "ability_pick":[0,1,2,3,4],
 "qualification":"8年零售电商风控与退款运营经验，主导过全渠道异常退款识别与处置分级项目；熟悉单笔级信号规则（高额/高价仅退款/无理由高额/部分退款高额）、客户级多维识别（退款率/笔数/无理由占比）、四级处置分级、边界案例核验与结构化清单输出；能够把多渠道退款台账转化为可审计、可复算、可执行的识别报告。",
 "prompt":prompt,
 "attach_list":"附件01_异常退款识别任务书与规则.xlsx；附件02_客户档案与经营台账.xlsx；附件03_退款申请明细台账.xlsx；附件04_渠道销售金额台账.xlsx；附件05_处置矩阵与边界核验口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为异常退款识别不是单表状态检查。附件01固化统计窗口、单笔/客户两级信号阈值和处置矩阵；附件02提供20名客户的主渠道、窗口订单数、销售金额与历史标记；附件03提供64条退款申请的渠道/类目/单价/金额/类型/原因/日期/状态/部分退款标记；附件04提供6渠道窗口销售金额用于退款率分母；附件05提供四级处置动作、主责岗位、SLA和15个边界核验口径。缺任一附件，规则判定、客户识别、处置分级或金额勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"全渠道异常退款识别与处置分级报告.xlsx（deliverables/，8个工作表：识别结论总览/规则判定复算/客户多维识别/处置分级归并/边界案例核验/结构化清单/金额勾稽/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出窗口、阈值、识别结果与风险数字；规则判定复算保留64条记录的有效标记、O1~O4命中与排除原因；客户多维识别保留20名客户的退款率/占比/命中数/异常单数；处置分级归并给出四级规则、逐户归并与执行队列要素；边界案例核验保留15案逐案结论；结构化清单输出12笔异常单、12家非正常客户与15案边界结论；金额勾稽桥接渠道/类型/类目/状态分项与合计；说明表保存源数据快照与口径。该底稿是风控处置、运营审核与法务复核的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"退款风控专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="异常退款规则判定 \\|\\|\\| 客户级与单笔级多维识别 \\|\\|\\| 处置分级归并 \\|\\|\\| 边界案例核验 \\|\\|\\| 结构化清单输出 [5/5]"
task_md=f'''---
title: 识别异常退款行为 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别异常退款行为 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 识别异常退款行为 |
| 对应岗位 | {spec["roles"]} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby全渠道异常退款识别。识别窗口2026-08-01至2026-10-29（90天），基准日2026-10-31，对象是64条退款申请与20名客户。任务链路为单笔级规则判定→客户级多维识别→处置分级归并→边界案例核验→结构化清单输出与金额勾稽。

## 与同波其他题区隔

- 本题只做**异常退款识别与处置分级**，不执行实际冻结、扣款、关店或法律处置，不做损耗金额核定与供应商追偿。
- 核心证据是单笔级O1~O4信号、客户级C1~C3信号、四级处置矩阵和15个边界核验口径。
- 处置结论为暂停退款通道/人工审核限流/纳入观察名单/正常四级互斥；边界核验结论为计入/不计入/待核验三类。
- 场景锚点为全渠道退款台账识别，不是损耗盘点、退货逆向物流核算或门店防损巡检。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 退款记录：64条；有效{stats_core["effective_orders"]}、窗口外{stats_core["window_excluded"]}、状态排除{stats_core["status_excluded"]}；异常退款单{stats_core["abnormal_orders"]}笔。
- 单笔信号：O1 {stats_core["order_signal_hits"]["o1"]}、O2 {stats_core["order_signal_hits"]["o2"]}、O3 {stats_core["order_signal_hits"]["o3"]}、O4 {stats_core["order_signal_hits"]["o4"]}，合计{stats_core["order_signal_hit_total"]}次。
- 客户信号：C1 {stats_core["customer_signal_hits"]["c1"]}、C2 {stats_core["customer_signal_hits"]["c2"]}、C3 {stats_core["customer_signal_hits"]["c3"]}，合计{stats_core["customer_signal_hit_total"]}次；命中客户{stats_core["hit_customers"]}名。
- 处置分级：暂停{stats_core["disposition_counts"]["暂停退款通道"]}、审核{stats_core["disposition_counts"]["人工审核限流"]}、观察{stats_core["disposition_counts"]["纳入观察名单"]}、正常{stats_core["disposition_counts"]["正常"]}，合计{sum(stats_core["disposition_counts"].values())}。
- 金额：有效退款{stats_core["refund_total"]:.2f}元、窗口销售{stats_core["sales_total"]:.2f}元、整体退款率{pct6(RATE_ALL)}。
- 边界案例：{stats_core["boundary_total"]}案；计入{stats_core["boundary_verdicts"]["计入"]}、不计入{stats_core["boundary_verdicts"]["不计入"]}、待核验{stats_core["boundary_verdicts"]["待核验"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_异常退款识别任务书与规则.xlsx、附件02_客户档案与经营台账.xlsx、附件03_退款申请明细台账.xlsx、附件04_渠道销售金额台账.xlsx、附件05_处置矩阵与边界核验口径.xlsx
- `deliverables/`（1）：全渠道异常退款识别与处置分级报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 识别异常退款行为 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别异常退款行为

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 识别异常退款行为 |
| 场景 | 全渠道异常退款识别：64条退款申请单笔规则判定、20客户多维识别、四级处置分级、15边界案例核验 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：异常退款规则判定、客户级与单笔级多维识别、处置分级归并、边界案例核验、结构化清单输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 统计窗口：2026-08-01至2026-10-29（90天，含首尾）；识别基准日2026-10-31。
- 对象：64条退款申请、20名客户、15个边界案例。
- 有效口径：状态=已完成且申请日期在窗口内；窗口外与状态排除不计入。
- 单笔信号：O1金额≥500.00、O2仅退款且单价≥200.00、O3无理由且金额≥300.00、O4部分退款且实退≥300.00，阈值含等于。
- 客户信号：C1退款率≥30%、C2有效笔数≥6、C3无理由占比≥40%；分母为0按0处理。
- 处置归并：命中≥2或异常单≥4暂停退款通道；命中=1或异常单2~3人工审核限流；异常单=1纳入观察名单；其余正常，四级互斥。

## 与同波题目的实质区隔

本题是“识别异常退款行为”P1题，不执行实际冻结、扣款、关店或法律处置，不做损耗金额核定与供应商追偿。与损耗盘点类题目相比，本题只识别退款侧异常信号；与逆向物流核算题目相比，本题按实退金额判定部分退款口径；与门店防损巡检题目相比，本题对象是线上全渠道退款台账而非线下盘点。

## 关键数字（stats.json实算）

- 记录：64条=有效{stats_core["effective_orders"]}+窗口外{stats_core["window_excluded"]}+状态排除{stats_core["status_excluded"]}；异常单{stats_core["abnormal_orders"]}笔。
- 信号：单笔命中{stats_core["order_signal_hit_total"]}次（O1 {stats_core["order_signal_hits"]["o1"]}/O2 {stats_core["order_signal_hits"]["o2"]}/O3 {stats_core["order_signal_hits"]["o3"]}/O4 {stats_core["order_signal_hits"]["o4"]}）；客户命中{stats_core["customer_signal_hit_total"]}次（C1 {stats_core["customer_signal_hits"]["c1"]}/C2 {stats_core["customer_signal_hits"]["c2"]}/C3 {stats_core["customer_signal_hits"]["c3"]}）。
- 处置：暂停{stats_core["disposition_counts"]["暂停退款通道"]}（{ids_text["暂停退款通道"]}）、审核{stats_core["disposition_counts"]["人工审核限流"]}、观察{stats_core["disposition_counts"]["纳入观察名单"]}、正常{stats_core["disposition_counts"]["正常"]}；合计{sum(stats_core["disposition_counts"].values())}，闭合差{stats_core["closure_differences"]["customer_disposition_sum"]}。
- 金额：有效退款{stats_core["refund_total"]:.2f}元、销售{stats_core["sales_total"]:.2f}元、退款率{pct6(RATE_ALL)}；四维分项闭合差全部为0。
- 边界：15案=计入{stats_core["boundary_verdicts"]["计入"]}+不计入{stats_core["boundary_verdicts"]["不计入"]}+待核验{stats_core["boundary_verdicts"]["待核验"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_异常退款识别任务书与规则.xlsx、附件02_客户档案与经营台账.xlsx、附件03_退款申请明细台账.xlsx、附件04_渠道销售金额台账.xlsx、附件05_处置矩阵与边界核验口径.xlsx
- deliverables/：全渠道异常退款识别与处置分级报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"window_start":W_START.isoformat(),"window_end":W_END.isoformat(),"as_of":AS_OF.isoformat(),
 "window_days":(W_END-W_START).days+1,
 "thresholds":{"o1_amount":float(AMT_HI),"o2_price":float(PRICE_HI),"o3_o4_amount":float(AMT_MID),"c1_rate":float(C_RATE),"c2_count":C_COUNT,"c3_ratio":float(C_REASON)},
 "customer_summary":{c["id"]:dict(name=c["name"],channel=c["channel"],order_count=c["order_count"],sales=float(c["sales"]),refund_count=c["refund_count"],refund_total=float(c["refund_total"]),reasonless_total=float(c["reasonless_total"]),rate=float(c["rate"]),reason_ratio=float(c["reason_ratio"]),nc=c["nc"],no=c["no"],disp=c["disp"],abnormal_rids=c["abnormal_rids"]) for c in CVALUES},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","effective":stats["effective_orders"],"abnormal":stats["abnormal_orders"],"dispositions":stats["disposition_counts"],"boundary":stats["boundary_verdicts"],"refund_total":stats["refund_total"],"refund_rate":stats["refund_rate"]},ensure_ascii=False))







