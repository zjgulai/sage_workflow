#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037425339436836 核验达人历史表现（棉朵BloomBaby 15名抖音/淘宝直播母婴带货达人×近6月成交战绩三方核验）。
交易转化导向核验：主证据为GMV三口径勾稽、成交转化复算、退款率与违规停播记录；不做内容质量维度（与T3区隔）。"""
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

TID = "7709037425339436836"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 30)          # 核验报告基准日：近6个月窗口已关闭
WINDOW_START = date(2026, 6, 1)           # 近6个月=2026-06-01至2026-11-30
WINDOW_DAYS = 183
# 核验阈值（全部实算判定，阈值同步写入附件01/05与交付物总览参数区）
VF_BRUSH, SESS_BRUSH = 0.50, 12           # 场均观看>粉丝50%且场次≤12 → 疑似刷量
CONV_FLOOR = 0.003                        # 复算成交转化<0.3% → 疑似刷量
SESS_MIN, GMV_MIN = 6, 800000             # 场次<6或结算GMV<80万 → 数据不足
CLAIM_DEV, SETTLE_DEV, CONV_DEV = 0.10, 0.05, 0.10   # 提报差异/结算勾稽/转化偏差界
REFUND_PRE, CLAIM_TOL = 0.20, 0.03        # 退款率>20%且提报≈平台(±3%) → 退款前GMV夸大
VETO_STOP, VETO_SEV, VETO_TOT = 21, 2, 3  # 停播≥21天 / 严重≥2且总数≥3 / 重大≥1 → 一票否决
S_BAND, A_BAND, B_BAND, C_BAND = 85, 70, 55, 40      # 复核评分分层界（100分制）
FEE = {"S": 80000, "A": 50000, "B": 30000, "C": 10000}  # 固定合作费（元/季）
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def f2(x): return float(money(x))
def p6(x): return float(D(str(x)).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))

# ---------- 达人主数据（输入事实，非结果） ----------
# (id,昵称,MCN,平台,粉丝量,近6月场次,场均观看,客单价,复购率,佣金率,结算GMV,退款率,提报口径,转化注入系数,违规键,同类SKU案例数)
ROSTER = [
 ("K01","安安孕育日记","蜂鸟互娱","抖音直播",420000,22,32000,170,0.25,0.18,3200000,0.08,"n",1.00,"K01",5),
 ("K02","小满育儿屋","星耀文化","淘宝直播",380000,20,29000,170,0.26,0.19,3150000,0.10,"n",1.00,"K02",5),
 ("K03","贝贝辅食记","青橙MCN","抖音直播",550000,24,37000,155,0.26,0.17,3350000,0.09,"n",1.00,"K03",6),
 ("K04","糖糖的童年","蜂鸟互娱","抖音直播",310000,18,24000,176,0.19,0.22,2350000,0.13,"n",1.00,"K04",4),
 ("K05","乐乐妈咪铺","云集传媒","淘宝直播",260000,16,21000,169,0.17,0.20,2100000,0.12,"mixed",1.00,"K05",3),
 ("K06","果果成长记","星耀文化","抖音直播",480000,21,33000,158,0.22,0.19,2720000,0.10,"n",1.00,"K06",5),
 ("K07","豆豆宝贝屋","青橙MCN","淘宝直播",290000,19,25000,172,0.18,0.21,2050000,0.24,"n",1.00,"K07",3),
 ("K08","安琪拉的育儿日记","云集传媒","抖音直播",350000,20,27000,181,0.20,0.20,2260000,0.11,"n",1.00,"K08",4),
 ("K09","乐乐多多妈","蜂鸟互娱","淘宝直播",240000,15,20000,190,0.16,0.23,1720000,0.14,"n",1.00,"K09",3),
 ("K10","糖糖妈妈说","星耀文化","抖音直播",330000,17,27000,175,0.14,0.19,1300000,0.12,"n",1.35,"K10",3),
 ("K11","星宝优选","云集传媒","淘宝直播",270000,18,23000,180,0.18,0.20,1940000,0.13,"n",1.00,"K11",3),
 ("K12","晨晨带娃记","青橙MCN","抖音直播",150000, 9,95000,165,0.15,0.22, 980000,0.15,"n",1.00,"K12",2),
 ("K13","优优宝贝铺","蜂鸟互娱","淘宝直播",220000,16,19000,178,0.17,0.21,1710000,0.16,"n",1.00,"K13",3),
 ("K14","乐贝母婴坊","星耀文化","抖音直播",300000,20,24000,174,0.21,0.19,2080000,0.10,"n",1.00,"K14",4),
 ("K15","新芽育儿记","云集传媒","抖音直播",120000, 4, 8000,160,0.14,0.20, 620000,0.18,"n",1.00,"K15",1),
]
MCN_OF = {r[0]: r[2] for r in ROSTER}
PLAT_OF = {r[0]: r[3] for r in ROSTER}
# 违规停播记录明细：(日期,违规类型,级别,处罚,停播天数)；级别∈一般/严重/重大
VIOL = {
 "K02":[("2026-07-14","话术规范","一般","口头警告",0)],
 "K04":[("2026-08-02","价格表述不规范","一般","警告",0),("2026-09-19","疑似虚假宣传","严重","限流7天+罚款",0)],
 "K06":[("2026-07-30","话术不规范","一般","警告",0),("2026-09-05","虚假宣传","严重","停播7天",7)],
 "K07":[("2026-08-21","发票信息不规范","一般","警告",0)],
 "K08":[("2026-10-11","售后响应超时","一般","警告",0)],
 "K09":[("2026-07-08","价格表述不规范","一般","警告",0),("2026-08-30","话术不规范","一般","警告",0),("2026-10-02","宣传用语过度","严重","停播3天",3)],
 "K10":[("2026-09-27","话术不规范","一般","警告",0)],
 "K11":[("2026-08-14","结算单证不规范","一般","警告",0)],
 "K12":[("2026-09-12","流量作弊","严重","扣除违规佣金+流量限流",0)],
 "K13":[("2026-07-19","话术不规范","一般","警告",0),("2026-08-16","虚假宣传","严重","停播7天",7),("2026-10-21","发票与宣传内容不符","严重","停播14天",14)],
 "K14":[("2026-08-09","售假/价格欺诈","重大","停播14天+罚款",14),("2026-09-30","话术不规范","一般","警告",0)],
}
# 同类母婴SKU案例：类目池×每达人案例数（成交额由公式实算，非硬编码）
SKU_CATS = ["婴儿奶粉","纸尿裤","婴儿湿巾","婴儿辅食","婴儿面霜","婴儿洗护","孕妇营养","童装",
            "婴儿推车","床品","吸奶器","积木玩具","安全座椅","保温杯"]
# 核验线索（附件04输入侧记录，非结论）
CLUES = {
 "K05":[("MCN提报记录","提报GMV口径含天猫旗舰店全店成交，超出直播间口径")],
 "K07":[("MCN提报记录","提报GMV按退款前支付口径填写，未扣除退款金额")],
 "K10":[("平台数据接口","成交转化率字段口径为曝光转化，与场观成交口径不一致")],
 "K11":[("结算流水核对","结算GMV与平台后台核验值存在差异，财务标记待核对")],
 "K12":[("平台流量巡检","场均观看与粉丝互动比异常偏高，已标记流量质量复核")],
 "K13":[("平台处罚记录","近6月违规处罚3次，累计停播21天")],
 "K14":[("平台处罚记录","重大违规1次（售假/价格欺诈），停播14天")],
 "K15":[("MCN提报记录","近6月仅4场直播，样本量不足，建议补充观测周期")],
}

# ---------- 逐达人实算 ----------
KOLS = []
for idx, row in enumerate(ROSTER):
    (kid,name,mcn,plat,fans,sess,view,aov,rep,comm,settle,refund,cmode,cinf,vkey,skuc) = row
    settle_d = money(settle); refund_d = D(str(refund)); rep_d = D(str(rep)); comm_d = D(str(comm))
    # 平台GMV=支付口径（退款前）；结算GMV=平台×(1-退款率) 的应得口径
    plat_d = money(D(settle) / (D(1) - refund_d))
    if kid == "K11":                      # 结算流水不一致样本：平台口径高于结算应得6%
        plat_d = money(plat_d * D("1.06"))
    claim_d = money(plat_d * D("1.18")) if cmode == "mixed" else plat_d
    viewers_total = view * sess
    orders = settle_d / D(aov)            # 成交笔数（期望口径，保留小数）
    conv = orders / D(viewers_total)     # 复算成交转化
    conv_rep = (conv * D(str(cinf))).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    # 三口径勾稽（Decimal 侧）
    exp_settle = plat_d * (D(1) - refund_d)
    settle_dev = (settle_d - exp_settle) / exp_settle
    claim_dev = (claim_d - plat_d) / plat_d
    conv_dev = (conv_rep - conv) / conv
    vf = D(view) / D(fans)
    insufficient = sess < SESS_MIN or settle_d < D(GMV_MIN)
    brush = (vf > D(str(VF_BRUSH)) and sess <= SESS_BRUSH) or conv < D(str(CONV_FLOOR))
    refund_pre = abs(claim_dev) < D(str(CLAIM_TOL)) and refund_d > D(str(REFUND_PRE))
    mixed = claim_dev > D(str(CLAIM_DEV))
    untrusted = brush or abs(settle_dev) > D(str(SETTLE_DEV))
    vevents = VIOL.get(vkey, [])
    v_maj = sum(1 for e in vevents if e[2] == "重大")
    v_sev = sum(1 for e in vevents if e[2] == "严重")
    v_gen = sum(1 for e in vevents if e[2] == "一般")
    v_stop = sum(e[4] for e in vevents)
    veto = v_maj > 0 or v_stop >= VETO_STOP or (v_sev >= VETO_SEV and v_maj + v_sev + v_gen >= VETO_TOT)
    # 复核评分（100分制，六组件；float 流水与 Excel 公式同序，供缓存值比对）
    sf, pf, rf, repf, commf = f2(settle_d), f2(plat_d), float(refund_d), float(rep_d), float(comm_d)
    convf = float(orders) / float(viewers_total)
    c1 = min(30.0, sf / 100000.0)
    c2 = min(20.0, convf * 500.0)
    c3 = max(0.0, 15.0 - rf * 60.0)
    c4 = min(15.0, repf * 60.0)
    c5 = min(10.0, float(skuc) * 2.0)
    c6v = 10.0
    c6v -= v_maj * 4.0
    c6v -= v_stop / 7.0
    c6v -= v_gen * 1.0
    c6v -= v_sev * 2.0
    c6 = max(0.0, c6v)
    score_raw = c1 + c2 + c3 + c4 + c5 + c6
    score = float(D(str(score_raw)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
    if insufficient: code = "U"
    elif veto: code = "V"
    elif untrusted: code = "T"
    elif score >= S_BAND: code = "S"
    elif score >= A_BAND: code = "A"
    elif score >= B_BAND: code = "B"
    elif score >= C_BAND: code = "C"
    else: code = "D"
    tier_name = {"S":"S·优先合作","A":"A·推荐合作","B":"B·观察合作","C":"C·暂缓合作",
                 "V":"D·一票否决","T":"D·数据不可信","U":"数据不足·暂缓","D":"D·不建议合作"}[code]
    # 分层依据（实算口径）
    if code == "U":
        basis = f"场次{sess}<{SESS_MIN}且结算GMV{settle_d/10000:.0f}万<{GMV_MIN//10000}万，样本不足待补"
    elif code == "V":
        parts = []
        if v_maj: parts.append(f"重大违规{v_maj}次")
        if v_stop >= VETO_STOP: parts.append(f"停播合计{v_stop}天")
        if v_sev >= VETO_SEV and v_maj + v_sev + v_gen >= VETO_TOT: parts.append(f"严重违规{v_sev}次且违规合计{v_maj+v_sev+v_gen}次")
        basis = "一票否决：" + "、".join(parts) + f"（复核评分{score:.2f}不启用）"
    elif code == "T":
        why = []
        if brush: why.append(f"场均观看/粉丝{float(vf)*100:.0f}%疑似刷量")
        if abs(settle_dev) > D(str(SETTLE_DEV)): why.append(f"结算勾稽差{float(settle_dev)*100:+.2f}%")
        basis = "数据不可信：" + "、".join(why) + f"（复核评分{score:.2f}不启用）"
    else:
        notes = []
        if mixed: notes.append("提报GMV含跨店口径需按平台口径修正")
        if refund_pre: notes.append("提报为退款前GMV口径需按结算口径修正")
        if abs(conv_dev) > D(str(CONV_DEV)): notes.append(f"报告转化率偏差{float(conv_dev)*100:+.1f}%需修正")
        basis = f"复核评分{score:.2f}分层{tier_name.split('·')[0]}级" + ("；" + "；".join(notes) if notes else "，三口径勾稽一致")
    # 预算（实算）
    fixed = FEE.get(code, 0) if code in ("S", "A", "B", "C") else 0
    comm_cost = money(settle_d * comm_d) if code in ("S", "A", "B") else D("0.00")
    budget = money(D(fixed) + comm_cost) if code in ("S", "A", "B", "C") else D("0.00")
    # float 流水：与交付物公式同序运算，供 OOXML 缓存值/语义复算比对
    exp_f = pf * (1.0 - rf)               # 平台GMV×(1-退款率)，与GMV表H列同序、不取整
    orders_f = sf / float(aov)
    convf = orders_f / float(viewers_total)
    rep_f = float(Decimal(str(convf * cinf)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
    conv_rep = D(str(rep_f))
    conv_dev_f = (rep_f - convf) / max(convf, 0.000001)
    settle_dev_f = (sf - exp_f) / max(exp_f, 1.0)
    claim_dev_f = (f2(claim_d) - pf) / max(pf, 1.0)
    vf_f = float(view) / max(float(fans), 1.0)
    h_comm = float(money(settle_d * comm_d)) if code in ("S", "A", "B") else 0.0
    g_fixed = float(fixed) if code in ("S", "A", "B", "C") else 0.0
    i_budget = float(money(D(str(g_fixed + h_comm)))) if code in ("S", "A", "B", "C") else 0.0
    KOLS.append(dict(id=kid, name=name, mcn=mcn, platform=plat, fans=fans, sessions=sess,
        viewers=view, aov=aov, rep=rep_d, comm=comm_d, skuc=skuc, settle=settle_d, refund=refund_d,
        platform_gmv=plat_d, claim_gmv=claim_d, viewers_total=viewers_total, orders=orders,
        conv=conv, conv_rep=conv_rep, conv_dev=conv_dev, settle_dev=settle_dev, claim_dev=claim_dev,
        vf=vf, insufficient=insufficient, brush=brush, refund_pre=refund_pre, mixed=mixed,
        untrusted=untrusted, veto=veto, v_maj=v_maj, v_sev=v_sev, v_gen=v_gen, v_stop=v_stop,
        v_count=len(vevents), comps=[c1, c2, c3, c4, c5, c6], score=score, code=code,
        tier_name=tier_name, basis=basis, fixed=fixed, comm_cost=comm_cost, budget=budget,
        convf=convf, sf=sf, rf=rf, repf=repf, commf=commf,
        orders_f=orders_f, conv_rep_f=rep_f, conv_dev_f=conv_dev_f,
        settle_dev_f=settle_dev_f, claim_dev_f=claim_dev_f, vf_f=vf_f,
        claim_f=f2(claim_d), plat_f=pf, exp_settle_f=exp_f,
        g_fixed=g_fixed, h_comm=h_comm, i_budget=i_budget))

# ---------- 汇总与断言（计数闭合+金额勾稽） ----------
CNT_CODE = Counter(k["code"] for k in KOLS)
CNT_TIER = Counter(k["tier_name"] for k in KOLS)
CNT_MIXED = sum(1 for k in KOLS if k["mixed"])
CNT_REFPRE = sum(1 for k in KOLS if k["refund_pre"])
CNT_SETTLE_BAD = sum(1 for k in KOLS if abs(k["settle_dev"]) > D(str(SETTLE_DEV)))
CNT_CONV_BAD = sum(1 for k in KOLS if abs(k["conv_dev"]) > D(str(CONV_DEV)))
CNT_BRUSH = sum(1 for k in KOLS if k["brush"])
CNT_INSUFF = sum(1 for k in KOLS if k["insufficient"])
CNT_VETO = sum(1 for k in KOLS if k["veto"])
assert len(KOLS) == 15
assert CNT_CODE == {"S": 3, "A": 4, "B": 2, "C": 1, "V": 2, "T": 2, "U": 1}, CNT_CODE
assert (CNT_MIXED, CNT_REFPRE, CNT_SETTLE_BAD, CNT_CONV_BAD, CNT_BRUSH, CNT_INSUFF, CNT_VETO) == (1, 1, 1, 1, 1, 1, 2)
# 金额勾稽：干净达人 结算≈平台×(1-退款率) 差<0.01%；K11 显式>5%
for k in KOLS:
    if k["id"] == "K11":
        assert abs(k["settle_dev"]) > D(str(SETTLE_DEV)) + D("0.003"), k["settle_dev"]
    else:
        assert abs(k["settle_dev"]) < D("0.0001"), (k["id"], k["settle_dev"])
    # 提报差异边界安全
    for b in (D(str(CLAIM_DEV)), D(str(CLAIM_TOL))):
        assert abs(abs(k["claim_dev"]) - b) > D("0.02") or k["mixed"] or k["refund_pre"], (k["id"], k["claim_dev"])
# 评分边界安全：进入分层者距阈值>1.2
for k in KOLS:
    if k["code"] in ("S", "A", "B", "C"):
        for b in (S_BAND, A_BAND, B_BAND, C_BAND):
            assert abs(k["score"] - b) > 1.2, (k["id"], k["score"], b)
# 转化偏差边界：K10>10%，其余<5%
for k in KOLS:
    dev = abs(k["conv_dev"])
    if k["id"] == "K10": assert dev > D(str(CONV_DEV)) + D("0.1"), dev
    else: assert dev < D("0.05"), (k["id"], dev)
# 刷量边界：K12观看/粉丝>60%，其余<20%
for k in KOLS:
    if k["id"] == "K12": assert k["vf"] > D("0.6")
    else: assert k["vf"] < D("0.2"), (k["id"], k["vf"])
TOT_SETTLE = sum((k["settle"] for k in KOLS), D("0.00"))
TOT_CLAIM = sum((k["claim_gmv"] for k in KOLS), D("0.00"))
TOT_PLAT = sum((k["platform_gmv"] for k in KOLS), D("0.00"))
TOT_ORDERS = sum((k["orders"] for k in KOLS), D("0"))
TOT_VIEW = sum((D(k["viewers_total"]) for k in KOLS), D("0"))
TOT_COMM = sum((money(k["settle"] * k["comm"]) for k in KOLS if k["code"] in ("S","A","B")), D("0.00"))
TOT_FIXED = sum((D(k["fixed"]) for k in KOLS), D("0"))
TOT_BUDGET = sum((k["budget"] for k in KOLS), D("0.00"))
VIOL_EVENTS = []
for k in KOLS:
    for e in VIOL.get(k["id"], []):
        VIOL_EVENTS.append(dict(kid=k["id"], day=dt(e[0]), vtype=e[1], level=e[2], penalty=e[3], stop=e[4]))
SKU_CASES = []
for i, k in enumerate(KOLS):
    for j in range(k["skuc"]):
        cat = SKU_CATS[(i * 5 + j * 3) % len(SKU_CATS)]
        amt = money(D("85000") * D(1 + D((i * 5 + j * 3) % 4) * D("0.11")) * D(1 + D(j % 3) * D("0.06")))
        SKU_CASES.append(dict(kid=k["id"], cat=cat, amt=amt, note=f"{k['name']}·{cat}带货案例"))
print("kols=15 codes:", dict(CNT_CODE), "mixed/refpre/settlebad/convbad/brush/insuff/veto:",
      CNT_MIXED, CNT_REFPRE, CNT_SETTLE_BAD, CNT_CONV_BAD, CNT_BRUSH, CNT_INSUFF, CNT_VETO)
for k in KOLS:
    print(f'  {k["id"]} {k["name"]:<12} score={k["score"]:5.1f} code={k["code"]} settle={float(k["settle"])/1e4:6.1f}w '
          f'conv={float(k["conv"])*100:5.2f}% repconv={float(k["conv_rep"])*100:5.2f}% dev={float(k["conv_dev"])*100:+5.1f}% '
          f'vf={float(k["vf"])*100:4.0f}% budget={float(k["budget"])/1e4:.1f}w')
print(f"totals: settle={float(TOT_SETTLE):.2f} claim={float(TOT_CLAIM):.2f} plat={float(TOT_PLAT):.2f} "
      f"orders={float(TOT_ORDERS):.1f} view={float(TOT_VIEW):.0f} comm={float(TOT_COMM):.2f} "
      f"fixed={float(TOT_FIXED):.0f} budget={float(TOT_BUDGET):.2f}")
print(f"viol_events={len(VIOL_EVENTS)} sku_cases={len(SKU_CASES)}")

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, DFMT = '0.00', '0.000000%', '#,##0', '0.000000', 'yyyy-mm-dd'
SCPF = '0.0'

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
# 附件01：达人核验任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验任务书",f"{ENTITY} · 达人历史战绩核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）达人运营与品牌合规团队"],
 ["核验对象","15名抖音/淘宝直播母婴带货达人近6个月（2026-06-01至2026-11-30）成交战绩"],
 ["核验性质","MCN提报口径、平台后台口径、结算流水口径三方交叉核验；以成交GMV与转化为主证据"],
 ["报告基准日",REPORT_DATE.isoformat()],["核验输出","达人历史战绩核验与合作分层报告.xlsx（分层结论+预算建议）"],
 ["口径边界","本题为交易转化导向核验：不评价内容质量、种草效果与合规宣称，仅核验成交数据真实性"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"GMV口径与勾稽规则",f"{ENTITY} · GMV三口径定义与勾稽规则",["口径项","定义","勾稽/判定规则"],[
 ["提报GMV","MCN按其报备口径提交的近6月直播成交GMV（元）","与平台后台GMV比对：|提报-平台|/平台>10%判口径混入（跨店/跨品类）"],
 ["平台GMV","平台后台核验的支付成功口径GMV（退款前，元）","为结算勾稽基准"],
 ["结算GMV","结算流水实际可结算口径GMV（元）","结算应得=平台GMV×(1-退款率)；|结算-应得|/应得>5%判结算流水不一致"],
 ["退款率","近6月订单退款金额/支付金额","退款率>20%且提报≈平台(±3%)判提报为退款前GMV夸大"],
 ["成交转化率","成交订单数/观看人次","复算=（结算GMV÷客单价）÷（场均观看×场次）；|报告-复算|/复算>10%判转化率不实"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","比率保留6位小数"],["勾稽要求","分项合计=合计，勾稽差=0","所有核验差异必须可复算"]],
 [16,52,72])
sheet_table(wb,"真实性核验与分层规则",f"{ENTITY} · 数据真实性核验、一票否决与分层预算规则",["规则项","阈值/条件","判定结果"],[
 ["观看人次","场均观看×近6月场次","复算转化分母"],
 ["成交笔数","结算GMV÷客单价","复算转化分子"],
 ["刷量判定","场均观看>粉丝量50%且场次≤12；或复算转化<0.3%","疑似刷量→数据不可信"],
 ["数据不足","场次<6 或 结算GMV<80万元","数据不足·暂缓，不评分分层"],
 ["一票否决","重大违规≥1次；或停播合计≥21天；或严重违规≥2次且违规总数≥3","一票否决·不建议合作"],
 ["结算流水不一致","|结算-平台×(1-退款率)|/应得>5%","数据不可信·不建议合作"],
 ["口径需修正","提报口径混入、退款前GMV夸大、转化率不实","按平台/结算口径修正后参与评分"],
 ["复核评分","结算GMV30+成交转化20+退款率15+复购率15+SKU经验10+合规记录10=100分","分层界：S≥85、A≥70、B≥55、C≥40、D<40"],
 ["固定合作费","S级8万/A级5万/B级3万/C级1万元每季","D/V/T/U级为0"],
 ["预估佣金成本","结算GMV×佣金率（仅S/A/B级计入建议预算）","C级仅固定费，佣金按实际另计"],
 ["统计闭合","15人全覆盖；分层互斥合计=15；金额勾稽差=0","见附件05统计口径"]],
 [20,52,72])
wb.save(os.path.join(ATT,"附件01_达人核验任务书与口径规则.xlsx"))

# 附件02：达人基础与履约台账（+同类母婴SKU案例明细）
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"达人基础台账",f"{ENTITY} · 15名达人基础与履约信息",
 ["达人ID","昵称","MCN","平台","粉丝量","近6月直播场次","场均观看","客单价","复购率","佣金率","同类SKU案例数"],
 [[k["id"],k["name"],k["mcn"],k["platform"],k["fans"],k["sessions"],k["viewers"],k["aov"],
   float(k["rep"]),float(k["comm"]),k["skuc"]] for k in KOLS],
 [10,16,12,10,12,14,12,10,10,10,14],{5:INT,6:INT,7:INT,8:NUM2,9:PCT6,10:PCT6,11:INT},
 ["粉丝量/场次/观看为平台后台口径；客单价、复购率、佣金率为MCN报备口径；案例数为近6月同类母婴SKU带货案例数。"])
sheet_table(wb,"同类母婴SKU案例明细",f"{ENTITY} · 同类母婴SKU带货案例明细（{len(SKU_CASES)}条）",
 ["达人ID","SKU类目","案例成交额","备注"],
 [[c["kid"],c["cat"],f2(c["amt"]),c["note"]] for c in SKU_CASES],
 [10,14,16,40],{3:NUM2},
 ["案例成交额为该达人近6月在同类目母婴SKU上的直播成交额，用于经验维度佐证；金额单位元。"])
wb.save(os.path.join(ATT,"附件02_达人基础与履约台账.xlsx"))

# 附件03：GMV与转化明细台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"GMV与转化明细",f"{ENTITY} · 达人GMV三口径与成交转化明细",
 ["达人ID","昵称","提报GMV","平台GMV","结算GMV","退款率","成交转化率（报告值）"],
 [[k["id"],k["name"],f2(k["claim_gmv"]),f2(k["platform_gmv"]),f2(k["settle"]),
   float(k["refund"]),float(k["conv_rep"])] for k in KOLS],
 [10,16,16,16,16,10,20],{3:NUM2,4:NUM2,5:NUM2,6:PCT6,7:PCT6},
 ["提报GMV为MCN报备口径；平台GMV为平台后台支付成功口径（退款前）；结算GMV为结算流水口径；"
  "成交转化率为MCN/平台报备的成交订单数÷观看人次口径，供与复算值比对。金额单位元。"])
sheet_table(wb,"口径说明",f"{ENTITY} · GMV与转化口径",["字段","口径","核验用途"],[
 ["提报GMV","MCN报备的近6月直播成交GMV","与平台GMV比对识别口径混入与夸大"],
 ["平台GMV","平台后台支付成功GMV（退款前）","结算勾稽基准=平台GMV×(1-退款率)"],
 ["结算GMV","结算流水实际可结算GMV","复核评分GMV分量与佣金成本基数"],
 ["退款率","退款金额÷支付金额","退款前口径夸大识别与结算勾稽分母修正"],
 ["成交转化率","成交订单数÷观看人次","与复算值（结算GMV÷客单价÷观看人次）比对识别注水"],
 ["观看人次","场均观看×场次","复算转化分母；场均观看异常高提示刷量"],
 ["成交笔数","结算GMV÷客单价","复算转化分子（期望口径）"]],
 [16,52,72])
wb.save(os.path.join(ATT,"附件03_GMV与转化明细台账.xlsx"))

# 附件04：违规停播记录与核验线索
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"违规停播记录明细",f"{ENTITY} · 达人违规停播记录明细（近6月，{len(VIOL_EVENTS)}条）",
 ["达人ID","日期","违规类型","级别","处罚","停播天数"],
 [[e["kid"],e["day"],e["vtype"],e["level"],e["penalty"],e["stop"]] for e in VIOL_EVENTS],
 [10,14,22,10,32,10],{2:DFMT,6:INT},
 ["级别分一般/严重/重大；停播天数为处罚决定的停播时长，限流不计入停播天数。"])
sheet_table(wb,"核验线索与差异备注",f"{ENTITY} · MCN/平台/财务侧核验线索记录",
 ["达人ID","线索来源","线索内容"],
 [[kid,src,note] for kid,cls in CLUES.items() for src,note in cls],
 widths=[10,16,80],
 notes=["线索为MCN报备记录、平台数据接口、平台流量巡检、平台处罚记录、结算流水核对等输入侧记录，"
  "仅为核验证据线索，不构成核验结论；结论以三方数据勾稽复算为准。"])
wb.save(os.path.join(ATT,"附件04_违规停播与核验线索台账.xlsx"))

# 附件05：分层评分与预算规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"评分权重表",f"{ENTITY} · 达人复核评分权重（100分制）",
 ["评分组件","满分","计算口径","数据来源"],[
 ["结算GMV规模",30,"MIN(30,结算GMV÷10万元)","结算流水口径GMV"],
 ["成交转化",20,"MIN(20,复算成交转化×500)","结算GMV÷客单价÷观看人次复算"],
 ["退款率",15,"MAX(0,15-退款率×60)","退款率（越低越好）"],
 ["复购率",15,"MIN(15,复购率×60)","MCN报备复购率"],
 ["同类SKU经验",10,"MIN(10,同类母婴SKU案例数×2)","近6月同类目带货案例"],
 ["合规记录",10,"MAX(0,10-重大×4-停播天数÷7-一般×1-严重×2)","违规停播记录明细"],
 ["合计",100,"六组件加总，ROUND保留1位小数","—"]],
 [18,8,60,40])
sheet_table(wb,"分层阈值与否决规则",f"{ENTITY} · 分层判定规则（互斥，按优先级）",
 ["判定层","适用条件","含义","预算口径"],[
 ["数据不足","场次<6 或 结算GMV<80万元","样本不足，不评分不分层，建议补充观测","预算0"],
 ["一票否决(V)","重大违规≥1；或停播合计≥21天；或严重≥2且违规总数≥3","硬性合规否决，不启用评分","预算0"],
 ["数据不可信(T)","疑似刷量 或 结算流水不一致","核心数据不可信，不启用评分","预算0"],
 ["S·优先合作","复核评分≥85 且数据可信","首选合作层","固定8万+佣金"],
 ["A·推荐合作","70≤评分<85 且数据可信","推荐合作层","固定5万+佣金"],
 ["B·观察合作","55≤评分<70 且数据可信","小额观察合作","固定3万+佣金"],
 ["C·暂缓合作","40≤评分<55 且数据可信","暂缓，建议小额测试","固定1万，佣金另计"],
 ["D·不建议合作","评分<40 且数据可信","不建议合作","预算0"]],
 [14,56,44,30])
sheet_table(wb,"预算规则矩阵",f"{ENTITY} · 合作预算建议规则",
 ["分层","固定合作费(元/季)","预估佣金成本口径","建议预算口径"],[
 ["S·优先合作",80000,"结算GMV×佣金率","固定费+佣金成本"],
 ["A·推荐合作",50000,"结算GMV×佣金率","固定费+佣金成本"],
 ["B·观察合作",30000,"结算GMV×佣金率","固定费+佣金成本"],
 ["C·暂缓合作",10000,"不计入建议额","仅固定费"],
 ["D·不建议合作/一票否决/数据不可信/数据不足",0,"不计入","0"]],
 [24,16,44,36])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["达人覆盖","15名达人全覆盖","逐项判定=15行"],
 ["分层互斥","数据不足/一票否决/数据不可信/S/A/B/C/D八类互斥","合计=15"],
 ["GMV勾稽","结算≈平台×(1-退款率)，差异>5%判不一致","干净样本勾稽差≈0"],
 ["转化复算","成交笔数=结算GMV÷客单价；复算转化=笔数÷观看人次","报告值偏差>10%判不实"],
 ["金额勾稽","分项合计=合计，差异=0","结算/平台/提报三口径合计均可复算"],
 ["预算闭合","固定费+佣金成本=建议预算；合计=各层加总","差异=0"]],
 [18,52,52])
wb.save(os.path.join(ATT,"附件05_分层评分与预算规则矩阵.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
# 快照行位（公式唯一事实源）
N_VIOL = len(VIOL_EVENTS); N_SKU = len(SKU_CASES)
MV  = "'核验底稿'!$A$7:$J$21"      # 达人主数据 15行
GV  = "'核验底稿'!$A$25:$F$39"     # GMV与转化 15行
VLA = "'核验底稿'!$A$43:$A$60"     # 违规达人ID列
VLD = "'核验底稿'!$D$43:$D$60"     # 违规级别列
VLF = "'核验底稿'!$F$43:$F$60"     # 停播天数列
SKA = "'核验底稿'!$A$64:$A$117"    # SKU案例达人ID列
S_, A_, B_, C_, V_, T_, U_ = "S","A","B","C","V","T","U"
OV = "'核验结论总览'"

# 预计算每达人 VLOOKUP 期望值
for k in KOLS:
    k["mv2"], k["mv4"], k["mv5"], k["mv6"], k["mv7"], k["mv8"], k["mv9"], k["mv10"] = (
        k["name"], k["platform"], k["fans"], k["sessions"], k["viewers"], k["aov"],
        float(k["rep"]), float(k["comm"]))
    k["gv2"], k["gv3"], k["gv4"], k["gv5"], k["gv6"] = (
        k["claim_f"], k["plat_f"], k["sf"], float(k["refund"]), k["conv_rep_f"])

wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 达人历史战绩核验与合作分层报告").font=TF; ws.merge_cells("A1:D1")
put(ws,3,1,"核验窗口",bold=True); put(ws,3,2,"2026-06-01至2026-11-30（近6个月）")
put(ws,4,1,"报告基准日",bold=True); put(ws,4,2,REPORT_DATE,fmt=DFMT)
params=[
 (5,"刷量-观看/粉丝界",VF_BRUSH,PCT6),(6,"刷量-场次上限",SESS_BRUSH,INT),(7,"刷量-复算转化下限",CONV_FLOOR,PCT6),
 (8,"数据不足-场次界",SESS_MIN,INT),(9,"数据不足-GMV界",GMV_MIN,NUM2),
 (10,"提报差异界",CLAIM_DEV,PCT6),(11,"结算勾稽差界",SETTLE_DEV,PCT6),(12,"转化偏差界",CONV_DEV,PCT6),
 (13,"退款前夸大-退款率界",REFUND_PRE,PCT6),(14,"退款前夸大-提报容差",CLAIM_TOL,PCT6),
 (15,"S级评分界",S_BAND,SCPF),(16,"A级评分界",A_BAND,SCPF),(17,"B级评分界",B_BAND,SCPF),(18,"C级评分界",C_BAND,SCPF),
 (19,"固定合作费-S级(元/季)",FEE["S"],NUM2),(20,"固定合作费-A级(元/季)",FEE["A"],NUM2),
 (21,"固定合作费-B级(元/季)",FEE["B"],NUM2),(22,"固定合作费-C级(元/季)",FEE["C"],NUM2),
 (23,"一票否决-停播天数界",VETO_STOP,INT),(24,"一票否决-严重次数界",VETO_SEV,INT),(25,"一票否决-违规总数界",VETO_TOT,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,27,j,h,bold=True,fill=HDR)
G="'GMV口径勾稽复算'"; R="'数据真实性核验'"; P2="'达人复核评分'"; BUD="'分层与预算建议'"
ov=[
 ("达人总数",("=COUNTA('达人复核评分'!A4:A18)",15),"15名达人全覆盖"),
 ("进入分层人数(S/A/B/C)",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"S")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"A")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"B")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"C")',10),"S+A+B+C合计"),
 ("S·优先合作",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"S")',3),"复核评分≥85且数据可信"),
 ("A·推荐合作",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"A")',4),"70≤评分<85"),
 ("B·观察合作",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"B")',2),"55≤评分<70"),
 ("C·暂缓合作",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"C")',1),"40≤评分<55"),
 ("一票否决(V)",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"V")',2),"重大违规/停播/严重违规否决"),
 ("数据不可信(T)",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"T")',2),"刷量或结算流水不一致"),
 ("数据不足(U)",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"U")',1),"场次<6或结算GMV<80万"),
 ("分层合计",("=SUM(B30:B36)",15),"八类互斥合计=15"),
 ("提报口径-口径混入",(f'=COUNTIF({G}!$L$4:$L$18,"口径混入")',1),"提报/平台差异>10%"),
 ("提报口径-退款前GMV夸大",(f'=COUNTIF({G}!$L$4:$L$18,"退款前GMV夸大")',1),"退款率>20%且提报≈平台"),
 ("提报口径-正常",(f'=COUNTIF({G}!$L$4:$L$18,"提报口径正常")',12),"三口径勾稽一致"),
 ("结算流水不一致",(f'=COUNTIF({G}!$L$4:$L$18,"结算流水不一致")',1),"|结算-应得|/应得>5%"),
 ("转化率不实",(f'=COUNTIF({R}!$X$4:$X$18,"转化率不实")',1),"|报告-复算|/复算>10%"),
 ("疑似刷量",(f'=COUNTIF({R}!$O$4:$O$18,"疑似刷量")',1),"观看/粉丝>50%且场次≤12或转化<0.3%"),
 ("数据不足判定",(f'=COUNTIF({R}!$P$4:$P$18,"数据不足")',1),"场次<6或结算GMV<80万"),
 ("复核评分均值",(f"=AVERAGE({P2}!$S$4:$S$18)",sum(k["score"] for k in KOLS)/15),"15人均值（含否决/不足样本分）"),
 ("结算GMV合计(15人)",(f"=SUM({R}!$H$4:$H$18)",float(TOT_SETTLE)),"结算流水口径合计"),
 ("平台GMV合计(15人)",(f"=SUM({G}!$E$4:$E$18)",float(TOT_PLAT)),"平台后台口径合计"),
 ("提报GMV合计(15人)",(f"=SUM({G}!$D$4:$D$18)",float(TOT_CLAIM)),"MCN提报口径合计"),
 ("固定合作费合计",(f"=SUM({BUD}!$G$4:$G$18)",float(TOT_FIXED)),"S/A/B/C级固定费加总"),
 ("预估佣金成本合计",(f"=SUM({BUD}!$H$4:$H$18)",float(TOT_COMM)),"S/A/B级结算GMV×佣金率"),
 ("建议预算合计(元/季)",(f"=SUM({BUD}!$I$4:$I$18)",float(TOT_BUDGET)),"固定费+佣金成本合计"),
]
for i,(name,(fml,exp),note) in enumerate(ov,28):
    put(ws,i,1,name,bold=True)
    put(ws,i,2,(fml,exp),fmt=(NUM2 if i in (46,47,48,49,50,51) else (SCPF if i==45 else INT)))
    put(ws,i,3,note)
autowidth(ws,[30,20,56]); wrap_all(ws,1); ws.freeze_panes="A28"

# GMV口径勾稽复算
ws=wb.create_sheet("GMV口径勾稽复算")
gh=["达人ID","昵称","平台","提报GMV","平台GMV","结算GMV","退款率","结算应得","结算勾稽差","勾稽差率","提报差异率","口径判定"]
ws.cell(1,1,f"{ENTITY} · GMV三口径勾稽复算（15名达人）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,k in enumerate(KOLS):
    r=4+i
    vals=[k["id"],
      (f'=VLOOKUP(A{r},{MV},2,FALSE)',k["mv2"]),
      (f'=VLOOKUP(A{r},{MV},4,FALSE)',k["mv4"]),
      (f'=VLOOKUP(A{r},{GV},2,FALSE)',k["gv2"]),
      (f'=VLOOKUP(A{r},{GV},3,FALSE)',k["gv3"]),
      (f'=VLOOKUP(A{r},{GV},4,FALSE)',k["gv4"]),
      (f'=VLOOKUP(A{r},{GV},5,FALSE)',float(k["refund"])),
      (f"=E{r}*(1-G{r})",k["plat_f"]*(1-float(k["refund"]))),
      (f"=F{r}-H{r}",k["sf"]-k["plat_f"]*(1-float(k["refund"]))),
      (f"=I{r}/MAX(H{r},1)",k["settle_dev_f"]),
      (f"=(D{r}-E{r})/MAX(E{r},1)",k["claim_dev_f"]),
      (f"=IF(ABS(J{r})>{OV}!$B$11,\"结算流水不一致\",IF(K{r}>{OV}!$B$10,\"口径混入\",IF(AND(ABS(K{r})<{OV}!$B$14,G{r}>{OV}!$B$13),\"退款前GMV夸大\",\"提报口径正常\")))",
       "结算流水不一致" if abs(k["settle_dev"])>D(str(SETTLE_DEV)) else ("口径混入" if k["mixed"] else ("退款前GMV夸大" if k["refund_pre"] else "提报口径正常")))]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:PCT6,8:NUM2,9:NUM2,10:PCT6,11:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,20,1,"口径判定汇总",bold=True); ws.merge_cells("A20:F20")
for j,h in enumerate(["判定","家数","","","",""],1): put(ws,21,j,h,bold=True,fill=HDR)
LBL=[("口径混入",CNT_MIXED),("退款前GMV夸大",CNT_REFPRE),("提报口径正常",15-CNT_MIXED-CNT_REFPRE-CNT_SETTLE_BAD),("结算流水不一致",CNT_SETTLE_BAD)]
for i,(lb,c) in enumerate(LBL):
    put(ws,22+i,1,lb); put(ws,22+i,2,(f'=COUNTIF($L$4:$L$18,"{lb}")',c),fmt=INT)
autowidth(ws,[10,16,10,14,14,14,10,14,12,10,10,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# 数据真实性核验
ws=wb.create_sheet("数据真实性核验")
rh=["达人ID","昵称","平台","粉丝量","近6月场次","场均观看","观看人次","结算GMV","客单价","成交笔数","复算转化","报告转化","转化偏差","观看/粉丝比","刷量判定","数据充足判定","违规总次数","停播天数合计","重大违规数","严重违规数","一般违规数","一票否决判定","核验结论","转化判定"]
ws.cell(1,1,f"{ENTITY} · 数据真实性核验（成交转化主证据，15名达人）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,k in enumerate(KOLS):
    r=4+i
    vt=k["viewers_total"]; ord_f=k["orders_f"]; convf=k["convf"]
    w_f=(f"=IF(P{r}=\"数据不足\",\"数据不足待补\",IF(V{r}=\"一票否决\",\"一票否决·不合作\","
         f"IF(O{r}=\"疑似刷量\",\"数据不可信·不建议\",IF({G}!L{r}=\"结算流水不一致\",\"数据不可信·不建议\","
         f"IF(OR({G}!L{r}=\"口径混入\",{G}!L{r}=\"退款前GMV夸大\",X{r}=\"转化率不实\"),\"数据需修正\",\"数据可信\")))))")
    wtxt=("数据不足待补" if k["insufficient"] else
          "一票否决·不合作" if k["veto"] else
          "数据不可信·不建议" if (k["brush"] or abs(k["settle_dev_f"])>SETTLE_DEV) else
          "数据需修正" if (k["mixed"] or k["refund_pre"] or abs(k["conv_dev_f"])>CONV_DEV) else "数据可信")
    vals=[k["id"],
      (f'=VLOOKUP(A{r},{MV},2,FALSE)',k["mv2"]),
      (f'=VLOOKUP(A{r},{MV},4,FALSE)',k["mv4"]),
      (f'=VLOOKUP(A{r},{MV},5,FALSE)',k["fans"]),
      (f'=VLOOKUP(A{r},{MV},6,FALSE)',k["sessions"]),
      (f'=VLOOKUP(A{r},{MV},7,FALSE)',k["viewers"]),
      (f"=F{r}*E{r}",vt),
      (f'=VLOOKUP(A{r},{GV},4,FALSE)',k["gv4"]),
      (f'=VLOOKUP(A{r},{MV},8,FALSE)',k["aov"]),
      (f"=H{r}/I{r}",ord_f),
      (f"=J{r}/MAX(G{r},1)",convf),
      (f'=VLOOKUP(A{r},{GV},6,FALSE)',k["conv_rep_f"]),
      (f"=(L{r}-K{r})/MAX(K{r},0.000001)",k["conv_dev_f"]),
      (f"=F{r}/MAX(D{r},1)",k["vf_f"]),
      (f"=IF(OR(AND(N{r}>{OV}!$B$5,E{r}<={OV}!$B$6),K{r}<{OV}!$B$7),\"疑似刷量\",\"正常\")","疑似刷量" if k["brush"] else "正常"),
      (f"=IF(OR(E{r}<{OV}!$B$8,H{r}<{OV}!$B$9),\"数据不足\",\"充足\")","数据不足" if k["insufficient"] else "充足"),
      (f"=COUNTIFS({VLA},A{r})",k["v_count"]),
      (f"=SUMIFS({VLF},{VLA},A{r})",k["v_stop"]),
      (f"=COUNTIFS({VLA},A{r},{VLD},\"重大\")",k["v_maj"]),
      (f"=COUNTIFS({VLA},A{r},{VLD},\"严重\")",k["v_sev"]),
      (f"=COUNTIFS({VLA},A{r},{VLD},\"一般\")",k["v_gen"]),
      (f"=IF(OR(S{r}>0,R{r}>={OV}!$B$23,AND(T{r}>={OV}!$B$24,Q{r}>={OV}!$B$25)),\"一票否决\",\"无\")","一票否决" if k["veto"] else "无"),
      (w_f,wtxt),
      (f"=IF(ABS(M{r})>{OV}!$B$12,\"转化率不实\",\"转化一致\")","转化率不实" if abs(k["conv_dev_f"])>CONV_DEV else "转化一致")]
    fmts={4:INT,5:INT,6:INT,7:INT,8:NUM2,9:NUM2,10:NUM2,11:PCT6,12:PCT6,13:PCT6,14:PCT6,17:INT,18:INT,19:INT,20:INT,21:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,16,10,10,12,12,12,14,10,12,11,11,10,11,10,12,11,12,11,11,11,12,20,11]); wrap_all(ws,1); ws.freeze_panes="A4"

# 达人复核评分
ws=wb.create_sheet("达人复核评分")
ph=["达人ID","昵称","平台","结算GMV","复购率","佣金率","同类SKU案例数","违规总次数","停播天数合计","重大违规数","严重违规数","一般违规数","结算GMV得分(30)","成交转化得分(20)","退款得分(15)","复购得分(15)","SKU经验得分(10)","合规得分(10)","复核评分(100)","分层代码","分层名称","分层依据"]
ws.cell(1,1,f"{ENTITY} · 达人复核评分与分层判定（100分制）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,k in enumerate(KOLS):
    r=4+i
    tier_f=(f"=IF({R}!P{r}=\"数据不足\",\"U\",IF({R}!V{r}=\"一票否决\",\"V\","
            f"IF(OR({R}!O{r}=\"疑似刷量\",{G}!L{r}=\"结算流水不一致\"),\"T\","
            f"IF(S{r}>={OV}!$B$15,\"S\",IF(S{r}>={OV}!$B$16,\"A\",IF(S{r}>={OV}!$B$17,\"B\",IF(S{r}>={OV}!$B$18,\"C\",\"D\")))))))")
    name_f=(f"=IF(T{r}=\"S\",\"S·优先合作\",IF(T{r}=\"A\",\"A·推荐合作\",IF(T{r}=\"B\",\"B·观察合作\","
            f"IF(T{r}=\"C\",\"C·暂缓合作\",IF(T{r}=\"V\",\"D·一票否决\",IF(T{r}=\"T\",\"D·数据不可信\","
            f"IF(T{r}=\"U\",\"数据不足·暂缓\",\"D·不建议合作\")))))))")
    vals=[k["id"],
      (f'=VLOOKUP(A{r},{MV},2,FALSE)',k["mv2"]),
      (f'=VLOOKUP(A{r},{MV},4,FALSE)',k["mv4"]),
      (f"={R}!H{r}",k["sf"]),
      (f'=VLOOKUP(A{r},{MV},9,FALSE)',k["mv9"]),
      (f'=VLOOKUP(A{r},{MV},10,FALSE)',k["mv10"]),
      (f"=COUNTIF({SKA},A{r})",k["skuc"]),
      (f"={R}!Q{r}",k["v_count"]),
      (f"={R}!R{r}",k["v_stop"]),
      (f"={R}!S{r}",k["v_maj"]),
      (f"={R}!T{r}",k["v_sev"]),
      (f"={R}!U{r}",k["v_gen"]),
      (f"=MIN(30,D{r}/100000)",k["comps"][0]),
      (f"=MIN(20,{R}!K{r}*500)",k["comps"][1]),
      (f"=MAX(0,15-{G}!G{r}*60)",k["comps"][2]),
      (f"=MIN(15,E{r}*60)",k["comps"][3]),
      (f"=MIN(10,G{r}*2)",k["comps"][4]),
      (f"=MAX(0,10-J{r}*4-I{r}/7-L{r}-K{r}*2)",k["comps"][5]),
      (f"=ROUND(M{r}+N{r}+O{r}+P{r}+Q{r}+R{r},1)",k["score"]),
      (tier_f,k["code"]),(name_f,k["tier_name"]),k["basis"]]
    fmts={4:NUM2,5:PCT6,6:PCT6,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:SCPF,14:SCPF,15:SCPF,16:SCPF,17:SCPF,18:SCPF,19:SCPF}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,16,10,14,10,10,14,12,12,12,12,12,13,13,12,12,13,12,12,10,16,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 分层与预算建议
ws=wb.create_sheet("分层与预算建议")
bh=["达人ID","昵称","平台","分层代码","分层名称","复核评分","固定合作费(元/季)","预估佣金成本(元/季)","建议预算(元/季)","预算依据"]
ws.cell(1,1,f"{ENTITY} · 合作分层结论与预算建议（15名达人）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,k in enumerate(KOLS):
    r=4+i
    if k["code"] in ("S","A","B"):
        jb=f"固定合作费{float(k['fixed'])/10000:.0f}万元+预估佣金{float(k['h_comm'])/10000:.2f}万元（结算GMV×佣金率）"
    elif k["code"]=="C":
        jb="固定合作费1万元小额测试预算，佣金按实际结算另计"
    elif k["code"]=="V":
        jb="一票否决（违规停播记录），不建议合作，预算0"
    elif k["code"]=="T":
        jb="核心成交数据不可信，不建议合作，预算0"
    else:
        jb="样本不足待补充观测，暂不投入预算"
    vals=[(f"={P2}!A{r}",k["id"]),(f"={P2}!B{r}",k["mv2"]),(f"={P2}!C{r}",k["mv4"]),
          (f"={P2}!T{r}",k["code"]),(f"={P2}!U{r}",k["tier_name"]),(f"={P2}!S{r}",k["score"]),
          (f"=IF(D{r}=\"S\",{OV}!$B$19,IF(D{r}=\"A\",{OV}!$B$20,IF(D{r}=\"B\",{OV}!$B$21,IF(D{r}=\"C\",{OV}!$B$22,0))))",k["g_fixed"]),
          (f"=IF(OR(D{r}=\"S\",D{r}=\"A\",D{r}=\"B\"),ROUND({R}!H{r}*{P2}!F{r},2),0)",k["h_comm"]),
          (f"=ROUND(G{r}+H{r},2)",k["i_budget"]),jb]
    fmts={6:NUM2,7:NUM2,8:NUM2,9:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
# 预算汇总行
put(ws,20,1,"合计",bold=True); ws.merge_cells("A20:F20")
put(ws,20,7,("=SUM(G4:G18)",float(TOT_FIXED)),fmt=NUM2,bold=True)
put(ws,20,8,("=SUM(H4:H18)",float(TOT_COMM)),fmt=NUM2,bold=True)
put(ws,20,9,("=SUM(I4:I18)",float(TOT_BUDGET)),fmt=NUM2,bold=True)
autowidth(ws,[10,16,10,10,16,10,16,18,16,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# 核验底稿（公式唯一数据源快照，全为值）
ws=wb.create_sheet("核验底稿")
ws.cell(1,1,f"{ENTITY} · 核验计算底稿快照").font=TF; ws.merge_cells("A1:L1")
ws.cell(3,1,"本表为复算公式唯一数据源：达人主数据快照（行7-21）、GMV与转化快照（行25-39）、"
              "违规停播快照（行43-60）、同类SKU案例快照（行64-117）。快照取自附件02/03/04，口径见附件01。").font=NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height=30
put(ws,5,1,"达人主数据快照（15行）",bold=True); ws.merge_cells("A5:J5")
for j,h in enumerate(["达人ID","昵称","MCN","平台","粉丝量","近6月场次","场均观看","客单价","复购率","佣金率"],1):
    put(ws,6,j,h,bold=True,fill=HDR)
ws.row_dimensions[6].height=28
for i,k in enumerate(KOLS):
    r=7+i
    vals=[k["id"],k["name"],k["mcn"],k["platform"],k["fans"],k["sessions"],k["viewers"],k["aov"],
          float(k["rep"]),float(k["comm"])]
    fmts={5:INT,6:INT,7:INT,8:NUM2,9:PCT6,10:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,23,1,"GMV与转化快照（15行）",bold=True); ws.merge_cells("A23:F23")
for j,h in enumerate(["达人ID","提报GMV","平台GMV","结算GMV","退款率","成交转化率(报告)"],1):
    put(ws,24,j,h,bold=True,fill=HDR)
ws.row_dimensions[24].height=28
for i,k in enumerate(KOLS):
    r=25+i
    vals=[k["id"],k["claim_f"],k["plat_f"],k["sf"],float(k["refund"]),k["conv_rep_f"]]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:PCT6,6:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,41,1,f"违规停播记录快照（{N_VIOL}行）",bold=True); ws.merge_cells("A41:F41")
for j,h in enumerate(["达人ID","日期","违规类型","级别","处罚","停播天数"],1):
    put(ws,42,j,h,bold=True,fill=HDR)
ws.row_dimensions[42].height=28
for i,e in enumerate(VIOL_EVENTS):
    r=43+i
    vals=[e["kid"],float(to_excel(e["day"])),e["vtype"],e["level"],e["penalty"],e["stop"]]
    fmts={2:DFMT,6:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
sku_label_row = 62
put(ws,sku_label_row,1,f"同类母婴SKU案例快照（{N_SKU}行）",bold=True); ws.merge_cells(f"A{sku_label_row}:D{sku_label_row}")
for j,h in enumerate(["达人ID","SKU类目","案例成交额","备注"],1):
    put(ws,sku_label_row+1,j,h,bold=True,fill=HDR)
ws.row_dimensions[sku_label_row+1].height=28
for i,c in enumerate(SKU_CASES):
    r=sku_label_row+2+i
    vals=[c["kid"],c["cat"],f2(c["amt"]),c["note"]]
    fmts={3:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,16,12,10,12,12,12,12,10,10,16,14,14,14,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A6"

# 统计与核验说明
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN="'核验底稿'"
stats_rows=[
 ("达人覆盖数",("=COUNTA('达人复核评分'!A4:A18)",15),"15名达人全覆盖"),
 ("分层代码闭合",('=COUNTIF(\'达人复核评分\'!$T$4:$T$18,"S")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"A")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"B")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"C")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"V")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"T")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"U")+COUNTIF(\'达人复核评分\'!$T$4:$T$18,"D")',15),"八类分层互斥合计=15"),
 ("主数据快照行数",(f"=COUNTA({SN}!$A$7:$A$21)",15),"核验底稿达人主数据"),
 ("GMV快照行数",(f"=COUNTA({SN}!$A$25:$A$39)",15),"核验底稿GMV与转化"),
 ("违规快照行数",(f"=COUNTA({SN}!$A$43:$A$60)",N_VIOL),"违规停播记录明细"),
 ("SKU案例快照行数",(f"=COUNTA({SN}!$A$64:$A$117)",N_SKU),"同类母婴SKU案例明细"),
 ("结算GMV勾稽",(f"=ROUND(SUM({SN}!$D$25:$D$39)-SUM('数据真实性核验'!$H$4:$H$18),2)",0.0),"快照合计=复算合计，差=0"),
 ("提报GMV勾稽",(f"=ROUND(SUM({SN}!$B$25:$B$39)-SUM({G}!$D$4:$D$18),2)",0.0),"快照合计=复算合计，差=0"),
 ("平台GMV勾稽",(f"=ROUND(SUM({SN}!$C$25:$C$39)-SUM({G}!$E$4:$E$18),2)",0.0),"快照合计=复算合计，差=0"),
 ("建议预算合计",(f"=SUM('分层与预算建议'!$I$4:$I$18)",float(TOT_BUDGET)),"固定费+佣金成本"),
 ("预估佣金成本合计",(f"=SUM('分层与预算建议'!$H$4:$H$18)",float(TOT_COMM)),"S/A/B级结算GMV×佣金率"),
 ("转化偏差最大值",("=MAX('数据真实性核验'!$M$4:$M$18)",max(k["conv_dev_f"] for k in KOLS)),"报告转化vs复算转化"),
 ("复核评分最高",("=MAX('达人复核评分'!$S$4:$S$18)",max(k["score"] for k in KOLS)),"100分制"),
 ("复核评分最低",("=MIN('达人复核评分'!$S$4:$S$18)",min(k["score"] for k in KOLS)),"100分制"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=NUM2 if "合计" in name or "勾稽" in name else (SCPF if "评分" in name else (PCT6 if "偏差" in name else INT))); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：结算GMV≈平台GMV×(1-退款率)；分项合计=合计；所有差异必须为0。",
 "数据不足与一票否决优先于评分分层；数据不可信（刷量/结算不一致）不启用评分。",
 "口径需修正类（口径混入/退款前GMV夸大/转化率不实）按平台与结算口径修正后参与评分。",
 "本报告基准日2026-11-30，核验窗口为近6个月（2026-06-01至2026-11-30）；预算建议为季度口径。"]
for k2,n in enumerate(notes,20):
    ws.cell(k2,1,n).font=NF; ws.merge_cells(start_row=k2,start_column=1,end_row=k2,end_column=4)
autowidth(ws,[22,16,14,64]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"达人历史战绩核验与合作分层报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "window":{"start":WINDOW_START.isoformat(),"end":REPORT_DATE.isoformat(),"days":WINDOW_DAYS},
 "kols":len(KOLS),"codes":{k2:CNT_CODE[k2] for k2 in ["S","A","B","C","V","T","U","D"]},
 "tier_names":{k2:CNT_TIER[k2] for k2 in CNT_TIER},
 "flags":{"口径混入":CNT_MIXED,"退款前GMV夸大":CNT_REFPRE,"结算流水不一致":CNT_SETTLE_BAD,
          "转化率不实":CNT_CONV_BAD,"疑似刷量":CNT_BRUSH,"数据不足":CNT_INSUFF,"一票否决":CNT_VETO},
 "totals":{"settle":float(TOT_SETTLE),"platform":float(TOT_PLAT),"claim":float(TOT_CLAIM),
           "orders":float(TOT_ORDERS),"viewers_total":float(TOT_VIEW),
           "comm_cost":float(TOT_COMM),"fixed_fee":float(TOT_FIXED),"budget":float(TOT_BUDGET)},
 "viol_events":len(VIOL_EVENTS),"sku_cases":len(SKU_CASES),
 "per_kol":[{"id":k["id"],"name":k["name"],"mcn":k["mcn"],"platform":k["platform"],
   "fans":k["fans"],"sessions":k["sessions"],"viewers":k["viewers"],"aov":k["aov"],
   "rep":float(k["rep"]),"comm":float(k["comm"]),"sku_cases":k["skuc"],
   "settle":float(k["settle"]),"platform_gmv":float(k["platform_gmv"]),"claim_gmv":float(k["claim_gmv"]),
   "refund":float(k["refund"]),"conv_reported":float(k["conv_rep"]),"conv_recalc":float(k["convf"]),
   "conv_dev":float(k["conv_dev_f"]),"settle_dev":float(k["settle_dev"]),"claim_dev":float(k["claim_dev"]),
   "vf":float(k["vf"]),"brush":k["brush"],"insufficient":k["insufficient"],"mixed":k["mixed"],
   "refund_pre":k["refund_pre"],"untrusted":k["untrusted"],"veto":k["veto"],
   "viol":{"total":k["v_count"],"maj":k["v_maj"],"sev":k["v_sev"],"gen":k["v_gen"],"stop":k["v_stop"]},
   "comps":[round(c,4) for c in k["comps"]],"score":k["score"],"code":k["code"],"tier":k["tier_name"],
   "fixed":k["g_fixed"],"comm_cost":float(k["h_comm"]),"budget":float(k["i_budget"]),"basis":k["basis"]} for k in KOLS],
 "thresholds":{"vf_brush":VF_BRUSH,"sess_brush":SESS_BRUSH,"conv_floor":CONV_FLOOR,
   "sess_min":SESS_MIN,"gmv_min":GMV_MIN,"claim_dev":CLAIM_DEV,"settle_dev":SETTLE_DEV,
   "conv_dev":CONV_DEV,"refund_pre":REFUND_PRE,"claim_tol":CLAIM_TOL,
   "veto_stop":VETO_STOP,"veto_sev":VETO_SEV,"veto_tot":VETO_TOT,
   "s_band":S_BAND,"a_band":A_BAND,"b_band":B_BAND,"c_band":C_BAND,"fees":FEE},
 "attachments":["附件01_达人核验任务书与口径规则.xlsx","附件02_达人基础与履约台账.xlsx",
   "附件03_GMV与转化明细台账.xlsx","附件04_违规停播与核验线索台账.xlsx","附件05_分层评分与预算规则矩阵.xlsx"],
 "deliverable":"达人历史战绩核验与合作分层报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json ----------
KD = {k["id"]: k for k in KOLS}
def wans(x): return f"{float(x)/10000:.2f}万元"
kol_summary = "；".join(
    f"{k['id']} {k['name']}（{k['tier_name']}，评分{k['score']:.1f}，结算GMV{wans(k['settle'])}，建议预算{wans(k['budget'])}）"
    for k in KOLS)
mean_score = sum(k["score"] for k in KOLS) / 15
golden = f"""《达人历史战绩核验与合作分层报告》目标结论
（棉朵BloomBaby · 15名抖音/淘宝直播母婴带货达人 · 近6个月2026-06-01至2026-11-30 · 报告基准日2026-11-30）

一、总体结论
15名达人全部完成三方口径核验。分层分布：S·优先合作3人、A·推荐合作4人、B·观察合作2人、C·暂缓合作1人、一票否决2人、数据不可信2人、数据不足1人；复核评分区间{min(k['score'] for k in KOLS):.1f}–{max(k['score'] for k in KOLS):.1f}分，均值{mean_score:.2f}分。结算GMV合计{float(TOT_SETTLE):,.2f}元，平台GMV合计{float(TOT_PLAT):,.2f}元，提报GMV合计{float(TOT_CLAIM):,.2f}元；建议预算合计{float(TOT_BUDGET):,.2f}元/季（固定合作费{float(TOT_FIXED):,.0f}元+预估佣金成本{float(TOT_COMM):,.2f}元）。

二、GMV三口径勾稽
结算应得=平台GMV×(1-退款率)。口径判定分布：提报口径正常12人、口径混入1人（{KD['K05']['name']}，提报含跨店口径，提报-平台差异超10%）、退款前GMV夸大1人（{KD['K07']['name']}，退款率24%>20%且提报≈平台）、结算流水不一致1人（{KD['K11']['name']}，结算-应得差异超5%，转数据不可信）。成交转化复算=（结算GMV÷客单价）÷（场均观看×场次），{KD['K10']['name']}报告转化率较复算值高约{KD['K10']['conv_dev_f']*100:.1f}%（>10%）判转化率不实，其余达人偏差均<5%。

三、数据真实性与否决
疑似刷量1人（{KD['K12']['name']}，场均观看/粉丝约{float(KD['K12']['vf'])*100:.0f}%>50%且场次{KD['K12']['sessions']}≤12）；数据不足1人（{KD['K15']['name']}，场次{KD['K15']['sessions']}<6且结算GMV{KD['K15']['settle']/10000:.0f}万元<80万元）；一票否决2人（{KD['K13']['name']}停播合计{KD['K13']['v_stop']}天且严重违规{KD['K13']['v_sev']}次、{KD['K14']['name']}重大违规{KD['K14']['v_maj']}次）。违规停播记录共{len(VIOL_EVENTS)}条，已逐条计入合规得分与否决判定。

四、分层结论与预算建议（逐人）
{kol_summary}

五、核验说明
本核验以成交GMV与转化为主证据，不评价内容质量与品牌宣称（与内容种草核验场景区隔）；MCN提报截图、平台接口与结算流水三方勾稽，差异>阈值即标记口径异常；数据不足与一票否决优先于评分分层；预算为季度口径，佣金按实际结算另计部分已在依据列注明。
"""
steps = [
 "锁定核验口径与窗口：确认近6个月窗口2026-06-01至2026-11-30已关闭，以结算流水为主证据、平台后台支付成功GMV（退款前）为勾稽基准，提报GMV仅作比对口径；金额Decimal+ROUND_HALF_UP保留2位、比率保留6位。",
 "GMV三口径勾稽复算：15名达人逐人复算结算应得=平台GMV×(1-退款率)，计算结算勾稽差率与提报差异率，按|结算-应得|/应得>5%、|提报-平台|/平台>10%、退款率>20%且提报≈平台(±3%)判定结算流水不一致/口径混入/退款前GMV夸大/提报口径正常。",
 "成交转化复算与刷量识别：成交笔数=结算GMV÷客单价、观看人次=场均观看×场次、复算转化=笔数÷观看人次，与报告转化比对（偏差>10%判转化率不实）；按场均观看>粉丝50%且场次≤12或复算转化<0.3%判疑似刷量。",
 "数据不足与一票否决判定：场次<6或结算GMV<80万元判数据不足；按违规记录汇总重大/严重/一般次数与停播天数，重大≥1次、停播合计≥21天、严重≥2次且违规总数≥3次任一命中判一票否决。",
 "达人复核评分：按结算GMV规模30分、成交转化20分、退款率15分、复购率15分、同类SKU经验10分、合规记录10分合成100分制评分（ROUND保留1位）。",
 "分层判定与预算输出并闭合：按数据不足→一票否决→数据不可信→S≥85/A≥70/B≥55/C≥40/D<40优先级互斥分层；S/A/B/C级核定固定合作费8万/5万/3万/1万元每季，S/A/B级加计预估佣金成本=结算GMV×佣金率；复核15人覆盖、八类分层合计=15、三口径合计与勾稽差=0。",
]
attach_list = "附件01_达人核验任务书与口径规则.xlsx；附件02_达人基础与履约台账.xlsx；附件03_GMV与转化明细台账.xlsx；附件04_违规停播与核验线索台账.xlsx；附件05_分层评分与预算规则矩阵.xlsx（5份）"
long_attach1 = ("本题需要5份附件，因为达人历史战绩核验不是单表比对。附件01固化核验窗口、GMV三口径定义与勾稽规则、真实性核验阈值、一票否决与分层预算规则；"
 "附件02提供15名达人的基础信息、近6月场次/场均观看/客单价/复购率/佣金率及同类母婴SKU案例明细，支撑复算分母分子与经验维度；"
 "附件03提供15人提报GMV、平台后台GMV、结算GMV、退款率与报告成交转化率，是三方口径勾稽与转化复算的主证据；"
 "附件04提供违规停播记录明细与MCN/平台/财务侧核验线索，支撑合规得分、一票否决与异常标记；"
 "附件05提供评分权重、分层阈值、否决规则与预算规则矩阵。缺任一附件，口径勾稽、转化复算、否决判定、评分分层或预算核定均不能唯一复算。")
long_attach2 = ("交付物含7张工作表：核验结论总览给出阈值参数区与15人分层分布、口径判定分布、三口径合计与预算合计等汇总数字；"
 "GMV口径勾稽复算保留15行三口径勾稽与口径判定；数据真实性核验保留15行复算转化、刷量/数据不足/否决/转化判定与核验结论；"
 "达人复核评分保留15行六组件得分与100分制评分、分层代码与名称；分层与预算建议保留15行固定费、佣金成本与建议预算；"
 "核验底稿保存达人主数据、GMV与转化、违规停播、SKU案例四类快照供公式唯一引用；统计与核验说明闭合15人覆盖、八类分层合计、"
 "违规18条与SKU案例54条计数及三口径金额勾稽差=0。该报告是达人筛选、合作审批与预算排期的执行依据，压缩会丢失证据链。")
# rubrics: 10组×7字段
R=lambda *a: list(a)
rubrics = [
 R("核验口径与窗口建立完整正确",
   "须明确近6个月窗口2026-06-01至2026-11-30已关闭、报告基准日2026-11-30；确立结算流水为主证据、平台后台支付成功GMV（退款前）为勾稽基准、MCN提报GMV仅作比对口径；金额Decimal+ROUND_HALF_UP保留2位、比率保留6位小数",
   "带货战绩核验的口径边界决定全部下游判定，窗口未关闭或口径混用会使勾稽失去基准",
   "附件01核验任务书与口径规则、交付物核验结论总览参数区",
   "窗口起止与基准日容差0天；金额精度±0.01元；比率±0.000001",
   "允许口径表述详略不同，但三口径定义、勾稽基准与精度规则必须可追溯到附件01",
   "只用提报GMV单方数据下结论、窗口错配或把退款前口径当结算口径——口径建立失败"),
 R("GMV三口径勾稽复算正确",
   f"15人逐人复算结算应得=平台GMV×(1-退款率)，结算勾稽差率、提报差异率全部可复算；口径判定分布为提报口径正常12人、口径混入1人、退款前GMV夸大1人、结算流水不一致1人；三口径合计结算{float(TOT_SETTLE):,.2f}元、平台{float(TOT_PLAT):,.2f}元、提报{float(TOT_CLAIM):,.2f}元",
   "结算勾稽是识别流水注水与口径混入的唯一硬证据，分母错一即全盘失真",
   "附件03GMV与转化明细台账、交付物GMV口径勾稽复算/统计与核验",
   "金额容差±0.01元；差异率容差±0.000001；判定分布须=12/1/1/1",
   "允许把正常达人合并列示，但四类判定计数与逐人标签必须可复算",
   "漏算退款率修正、把结算流水不一致计入正常、或合计与明细不符——勾稽失败"),
 R("口径异常识别完整准确",
   f"须识别{KD['K05']['name']}提报口径混入（提报-平台差异>10%）、{KD['K07']['name']}退款前GMV夸大（退款率24%>20%且提报≈平台±3%）、{KD['K11']['name']}结算流水不一致（|结算-应得|/应得>5%）三类口径异常并给出处置（口径混入与退款前夸大按平台/结算口径修正后参与评分，结算不一致判数据不可信）",
   "三类口径异常对应MCN报备常见造假手法，识别完整性是核验价值核心",
   "附件03GMV明细、附件04核验线索、交付物GMV口径勾稽复算口径判定列",
   "达人识别容差0人；差异率阈值10%/5%/3%不得放宽",
   "允许异常归并表述，但每位异常达人ID、异常类型与处置路径必须唯一",
   "漏判任一口径异常或把结算流水不一致当口径问题修正后照常评分——识别失败"),
 R("成交转化复算与转化率不实识别正确",
   f"成交笔数=结算GMV÷客单价、观看人次=场均观看×场次、复算转化=笔数÷观看人次；{KD['K10']['name']}报告转化率较复算值偏差约+{KD['K10']['conv_dev_f']*100:.1f}%（>10%）判转化率不实，其余14人偏差均<5%判转化一致",
   "转化注水是带货战绩造假高发点，复算分子分母必须来自结算与平台口径而非报备值",
   "附件02履约台账、附件03转化字段、交付物数据真实性核验复算转化/转化判定列",
   "复算转化容差±0.000001；偏差率阈值10%；K10偏差须>20%",
   "允许转化率用百分数或小数表示，但复算公式与判定阈值必须一致",
   "直接采信报告转化率、分母用粉丝量替代观看人次、或漏判K10——复算失败"),
 R("刷量识别正确",
   f"{KD['K12']['name']}场均观看/粉丝约{float(KD['K12']['vf'])*100:.0f}%>50%且近6月场次{KD['K12']['sessions']}≤12，判疑似刷量→数据不可信；其余达人观看/粉丝比均<20%判正常；复算转化<0.3%为并列触发条件",
   "观看/粉丝比异常是直播间刷量的典型流量特征，需与场次规模联动判定避免误伤爆款",
   "附件02粉丝量/场次/场均观看、交付物数据真实性核验观看/粉丝比与刷量判定列",
   "观看/粉丝比阈值50%、场次上限12、转化下限0.3%，判定容差0人",
   "允许只用单条件命中判定，但两个触发条件与阈值不得改动",
   "漏判K12或把观看/粉丝比正常达人误判刷量——刷量识别失败"),
 R("一票否决与数据不足识别正确",
   f"一票否决2人：{KD['K13']['name']}停播合计{KD['K13']['v_stop']}天≥21天且严重违规{KD['K13']['v_sev']}次、{KD['K14']['name']}重大违规{KD['K14']['v_maj']}次；数据不足1人：{KD['K15']['name']}场次{KD['K15']['sessions']}<6且结算GMV{KD['K15']['settle']/10000:.0f}万元<80万元；两类判定优先于评分分层",
   "重大违规、长停播与样本不足是合作硬否决项，优先级高于任何评分结果",
   "附件04违规停播记录、附件02场次/结算GMV、交付物数据真实性核验否决/数据充足判定列",
   "否决阈值：重大≥1次、停播≥21天、严重≥2次且违规总数≥3次；数据不足：场次<6或结算GMV<80万元；容差0人",
   "允许否决理由合并表述，但触发条件、优先级顺序（数据不足>否决>不可信>评分）必须一致",
   "对K13/K14/K15漏判或让其进入S/A/B/C评分分层——否决/不足识别失败"),
 R("达人复核评分计算正确",
   f"100分制六组件：结算GMV规模MIN(30,GMV÷10万)+成交转化MIN(20,复算转化×500)+退款率MAX(0,15-退款率×60)+复购率MIN(15,复购率×60)+同类SKU经验MIN(10,案例数×2)+合规记录MAX(0,10-重大×4-停播÷7-一般-严重×2)；15人评分{min(k['score'] for k in KOLS):.1f}–{max(k['score'] for k in KOLS):.1f}分、均值{mean_score:.2f}分全部正确",
   "评分是分层的唯一量化依据，组件权重与口径错一分则分层可能翻转",
   "附件05评分权重表、交付物达人复核评分M-R列与S列",
   "单组件容差±0.05分、总评分容差±0.1分；ROUND保留1位小数",
   "允许组件展示顺序调整，但权重、公式与取整规则必须与附件05一致",
   "用报备转化率代替复算转化、漏扣违规停播合规分、或总分与组件加总不符——评分失败"),
 R("分层判定互斥与优先级正确",
   f"按数据不足→一票否决→数据不可信→S≥85/A≥70/B≥55/C≥40/D<40优先级互斥判定；分布为S3人（{KD['K01']['name']}、{KD['K02']['name']}、{KD['K03']['name']}）、A4人、B2人、C1人、V2人、T2人（{KD['K11']['name']}、{KD['K12']['name']}）、U1人，八类合计=15",
   "分层互斥保证每人唯一结论，优先级顺序防止不可信数据被评分洗白",
   "附件05分层阈值与否决规则、交付物达人复核评分分层代码列/核验结论总览",
   "分层计数容差0人；阈值85/70/55/40不得改动；合计必须=15",
   "允许分层名称文案不同，但代码集合、计数与互斥逻辑必须一致",
   "分层重叠或漏人、让数据不可信/否决者进入评分层、或计数合计≠15——分层失败"),
 R("分层结论与预算建议输出正确闭合",
   f"S/A/B/C级核定固定合作费8万/5万/3万/1万元每季，S/A/B级加计预估佣金成本=结算GMV×佣金率；建议预算合计{float(TOT_BUDGET):,.2f}元/季（固定费{float(TOT_FIXED):,.0f}元+佣金{float(TOT_COMM):,.2f}元），V/T/U/D级预算0；逐人预算依据可追溯",
   "预算建议是核验结论的落地输出，固定费与佣金口径混淆会直接造成预算错误",
   "附件05预算规则矩阵、交付物分层与预算建议/核验结论总览",
   "金额容差±0.01元；合计=各行加总差异=0；C级仅固定费佣金另计",
   "允许预算粒度调整（如按月折算），但固定费档位、佣金基数与合计勾稽必须一致",
   "给V/T/U级编制预算、C级误计佣金入建议额、或合计与明细不符——预算输出失败"),
 R("统计闭合与交付完整性（加分项）",
   f"15人全覆盖、八类分层互斥合计=15、违规停播{len(VIOL_EVENTS)}条与SKU案例{len(SKU_CASES)}条计数闭合、三口径合计与结算/平台/提报勾稽差=0、交付物7表含真实公式与说明页",
   "统计闭合是报告可审计性的底线，加分项考察全链路严谨性",
   "交付物统计与核验说明、核验底稿快照、stats.json",
   "计数容差0；勾稽差=0；工作表数=7",
   "允许说明文字详略不同，但闭合断言与快照引用关系必须完整",
   "计数不闭合、勾稽差非零或缺底稿快照导致公式不可复算——完整性失败"),
]
spec = {
 "tid": TID, "s2": "达人筛选与合作工作流", "s3": "核验达人历史表现", "industry": "零售电商",
 "meta_hit": True,
 "skill_desc": "达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建联、历史表现核验、报价评估、合作审批、履约监控与结算的全链路质量门禁。",
 "roles": "达人运营负责人、品牌内容负责人、MCN商务、社媒投放专员、品牌合规专员",
 "ability_options": "核验达人历史表现 ||| 达人战绩数据真实性核验 ||| 达人复核评分与分层判定 ||| 一票否决与数据不足识别 ||| 分层结论与预算建议输出",
 "ability_pick": [0, 1, 2, 3, 4],
 "qualification": "8年母婴品牌达人运营与带货战绩核验经验，主导过MCN提报、平台后台与结算流水三方口径的交叉核验闭环；熟悉GMV三口径勾稽（提报/平台支付成功/结算可结算）、成交转化复算（结算GMV÷客单价÷观看人次）、退款前口径夸大识别、刷量与数据不足判定、一票否决规则、100分制复核评分与分层预算核定；能够把达人台账、GMV明细、违规停播记录与结算流水转化为可审计、可复算的达人核验报告。",
 "prompt": ("你是棉朵BloomBaby达人运营负责人。棉朵BloomBaby计划在2026年12月年货节前与一批抖音/淘宝直播母婴带货达人开展合作，"
   "需对15名候选达人近6个月（2026-06-01至2026-11-30）的成交战绩开展历史表现核验，输出《达人历史战绩核验与合作分层报告.xlsx》，"
   "供达人筛选、合作审批与预算排期使用。\n\n"
   "现提供：附件01达人核验任务书与口径规则（核验范围、GMV三口径定义与勾稽规则、真实性核验阈值、一票否决与分层预算规则）；"
   "附件02达人基础与履约台账（15名达人基础信息、近6月场次/场均观看/客单价/复购率/佣金率及同类母婴SKU案例明细）；"
   "附件03 GMV与转化明细台账（15名达人提报GMV、平台后台GMV、结算GMV、退款率与报告成交转化率）；"
   "附件04违规停播与核验线索台账（违规停播记录明细与MCN/平台/财务侧核验线索）；"
   "附件05分层评分与预算规则矩阵（评分权重、分层阈值、否决规则与预算规则）。\n\n"
   "请完成：①建立核验口径：以结算流水为主证据，平台后台支付成功GMV（退款前）为结算勾稽基准，MCN提报GMV与平台/结算口径交叉比对；"
   "②GMV三口径勾稽复算：结算应得=平台GMV×(1-退款率)，|结算-应得|/应得>5%判结算流水不一致；|提报-平台|/平台>10%判口径混入；"
   "退款率>20%且提报≈平台（±3%）判退款前GMV夸大；③成交转化复算：成交笔数=结算GMV÷客单价，复算转化=成交笔数÷（场均观看×场次），"
   "|报告转化-复算转化|/复算>10%判转化率不实；④数据真实性核验：场均观看>粉丝量50%且场次≤12、或复算转化<0.3%判疑似刷量；"
   "场次<6或结算GMV<80万元判数据不足；按违规记录判定一票否决（重大违规≥1次、停播合计≥21天、严重违规≥2次且违规总数≥3次）；"
   "⑤达人复核评分：按结算GMV规模30分、成交转化20分、退款率15分、复购率15分、同类SKU经验10分、合规记录10分合成100分制评分；"
   "⑥分层判定与预算建议：按数据不足→一票否决→数据不可信→S≥85/A≥70/B≥55/C≥40/D<40优先级互斥分层，"
   "输出S/A/B/C级固定合作费（8万/5万/3万/1万元每季）+预估佣金成本（结算GMV×佣金率，仅S/A/B计入）建议预算，并闭合15人覆盖与金额勾稽。"),
 "attach_list": attach_list,
 "long_attach1": long_attach1,
 "steps": steps,
 "golden": golden,
 "deliverable": "达人历史战绩核验与合作分层报告.xlsx（deliverables/，7个工作表：核验结论总览/GMV口径勾稽复算/数据真实性核验/达人复核评分/分层与预算建议/核验底稿/统计与核验，真实公式含OOXML缓存）",
 "long_attach2": long_attach2,
 "rubrics": rubrics,
 "online": False, "difficulty": "high", "position": "达人运营负责人",
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)
print("spec.json written")
