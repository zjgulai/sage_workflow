#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037440187715371 经销商进销存月度监控（棉朵BloomBaby 12经销商×20SKU×8周，三类口径统一）。"""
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

TID = "7709037440187715371"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
INDUSTRY, S2, S3 = "零售电商", "经销商经营工作流", "监控经销商进销存"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def qty(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))
def dt(s): return date.fromisoformat(s)

# ---------- 监控窗口与阈值 ----------
# 8个自然周（周一~周日）：W1=2026-09-07 ~ W8=2026-10-26~11-01，报告基准日=窗口结束后7天
WEEK_START = date(2026, 9, 7)
assert WEEK_START.isoweekday() == 1
WEEKS = [f"W{i}" for i in range(1, 9)]
WEEK_DATES = [(WEEK_START + timedelta(weeks=i-1), WEEK_START + timedelta(weeks=i) - timedelta(days=1)) for i in range(1, 9)]
WINDOW_DAYS = 8 * 7                      # 56天
REPORT_DATE = WEEK_DATES[-1][1] + timedelta(days=7)
# SKU级呆滞判定
STAGNANT_DAYS = 180                       # SKU周转天数>180天判呆滞
# 经销商级阈值
OVERSTOCK_DAYS, SEVERE_DAYS = 90, 120      # 压货：周转天数>90；>120严重
STALE_SHARE, SEVERE_STALE = 0.10, 0.20    # 滞销：呆滞库存占比>10%；>20%严重
STOCKOUT_RATE, SEVERE_STOCKOUT = 0.05, 0.10  # 断货率=断货SKU周数/160；>5%风险、>10%严重
RECON_ANOMALY_MIN = 2                     # 对账异常SKU数≥2 → 数据缺失风险
TURN_EXCELLENT, TURN_WATCH = 45, 60       # 优秀/良好周转天数界
STOCKOUT_EXCELLENT = 0.02                 # 优秀断货率界
STALE_EXCELLENT = 0.05                    # 优秀呆滞占比界
SHIP_TOL_ABS, SHIP_TOL_RATE = 2, 0.05     # 发货-入库差异容差：max(2,5%)
SALES_TOL_ABS, SALES_TOL_RATE = 2, 0.03   # 动销口径差异容差：max(2,3%)
SKU_WEEK_TOTAL = 20 * 8                   # 160 SKU周/经销商

# ---------- 经销商主数据（12家） ----------
# id, 名称, 区域, 合作等级, ERP系统, 规模系数, 风险配置
# cfg: stockout=断货SKU周数, recon=对账异常SKU数, stale=呆滞经销商, stale_cover=(lo,hi)呆滞备货倍数, cover=(lo,hi)整体备货倍数
DEALERS = [
 ("D-01","康贝母婴商贸（华东）","华东","战略","用友畅捷通T+","1.60",{}),
 ("D-02","优婴实业（华南）","华南","核心","金蝶云星空","1.42",{}),
 ("D-03","安欣日用百货（华北）","华北","核心","管家婆分销ERP","1.28",{"stockout":9}),
 ("D-04","乐苗商贸（西南）","西南","成长","秦丝进销存","0.88",{"recon":2}),
 ("D-05","中贝供应链（华中）","华中","核心","聚水潭","1.15",{"stockout":12}),
 ("D-06","童乐家商业（东北）","东北","成长","管家婆分销ERP","0.92",{"recon":3}),
 ("D-07","美孕选品（华东）","华东","成长","秦丝进销存","0.78",{"stale":1,"stale_cover":(6.0,8.5)}),
 ("D-08","康达医药连锁（华南）","华南","核心","金蝶云星空","1.38",{"stale":1,"stale_cover":(10.0,14.0),"cover":(1.3,1.7),"recon":2}),
 ("D-09","汇婴网络（线上）","线上","战略","自研中台","1.72",{"stockout":18,"recon":3,"cover":(1.6,2.0)}),
 ("D-10","信迈商贸（西北）","西北","成长","秦丝进销存","0.82",{"cover":(1.9,2.4)}),
 ("D-11","百悦母婴（华中）","华中","核心","用友畅捷通T+","1.30",{"stockout":4}),
 ("D-12","益苗经销（西南）","西南","观察","管家婆分销ERP","0.62",{"stockout":11,"stale":1,"stale_cover":(6.0,8.5),"recon":2}),
]
DEALER_IDS = [d[0] for d in DEALERS]
DIDX = {d[0]: i for i, d in enumerate(DEALERS)}

# ---------- 核心SKU主数据（20个） ----------
# code, 名称, 品类, 速度级(A/B/C), 成本单价, 零售价
SKUS = [
 ("SKU01","婴儿纸尿裤NB码52片","纸尿裤","A",28.50,45.90),
 ("SKU02","婴儿纸尿裤M码44片","纸尿裤","A",27.80,44.50),
 ("SKU03","婴儿纸尿裤L码38片","纸尿裤","A",26.90,42.80),
 ("SKU04","婴儿拉拉裤XL码34片","纸尿裤","A",25.60,41.90),
 ("SKU05","婴儿配方奶粉1段900g","奶粉","A",168.00,218.00),
 ("SKU06","婴儿配方奶粉2段800g","奶粉","A",175.50,228.00),
 ("SKU07","婴儿配方奶粉3段700g","奶粉","A",182.00,235.50),
 ("SKU08","婴儿湿巾80抽补充装","湿巾","A",9.80,15.90),
 ("SKU09","婴儿棉柔巾100抽","纸品","A",11.50,18.80),
 ("SKU10","母婴专用抽纸3层120抽","纸品","B",8.90,14.50),
 ("SKU11","PPSU奶瓶300ml防胀气","喂养","B",32.00,52.00),
 ("SKU12","婴儿硅胶奶嘴Y孔2只装","喂养","B",12.80,21.50),
 ("SKU13","婴儿安抚巾绗缝款","服饰","B",15.60,26.90),
 ("SKU14","婴儿连体衣58码纯棉","服饰","B",22.50,39.90),
 ("SKU15","婴儿纱布浴巾90×90cm","服饰","C",18.90,31.50),
 ("SKU16","婴儿保湿面霜50g","护理","C",24.50,39.90),
 ("SKU17","婴儿洗发水300ml","护理","C",26.00,42.00),
 ("SKU18","婴儿润肤乳200ml","护理","C",23.80,38.80),
 ("SKU19","婴儿辅食吸吸乐7月+","喂养","B",16.90,28.90),
 ("SKU20","婴儿指甲剪套装安全款","护理","C",8.50,15.90),
]
SKUIDS = [s[0] for s in SKUS]
SIDX = {s[0]: i for i, s in enumerate(SKUS)}
SKU_NAME = {s[0]: s[1] for s in SKUS}
SKU_CAT = {s[0]: s[2] for s in SKUS}
SKU_COST = {s[0]: D(str(s[4])) for s in SKUS}
SKU_PRICE = {s[0]: D(str(s[5])) for s in SKUS}
C_SKUS = [s[0] for s in SKUS if s[3] == "C"]           # 长尾SKU：SKU15~SKU18、SKU20
B_SKUS = [s[0] for s in SKUS if s[3] == "B"]
A_SKUS = [s[0] for s in SKUS if s[3] == "A"]
VEL_BASE = {"A": 1.00, "B": 0.55, "C": 0.16}
VEL = {s[0]: VEL_BASE[s[3]] * (0.90 + 0.20 * ((SIDX[s[0]] * 37 + 11) % 10) / 10.0) for s in SKUS}

# ---------- 需求生成参数 ----------
BASE_QTY = 46.0                # 标准经销商单SKU周均需求基数
PW = [1.00, 1.04, 1.08, 1.14, 1.20, 1.10, 0.96, 0.88]   # 周度季节系数（W5促销峰值）

def jitter(did, sid, w):
    """确定性抖动 [0,1)：经销商×SKU×周 唯一但可复现。"""
    return ((DIDX[did] * 37 + SIDX[sid] * 61 + w * 13 + DIDX[did] * SIDX[sid] * 7) % 100) / 100.0

def base_weekly(did, sid):
    scale = float(DEALERS[DIDX[did]][5])
    return BASE_QTY * scale * VEL[sid]

# ---------- 断货计划：按经销商配置生成 (dealer, sku, week) 集合 ----------
# 断货周只落在 A/B 速度SKU上（高动销SKU断货才有监控意义），每个SKU最多断6周
STOCKOUTS = {}   # (did,sid) -> set(week_idx 0..7)
for d in DEALERS:
    did, cfg = d[0], d[6]
    n = cfg.get("stockout", 0)
    if not n:
        continue
    cand = [s for s in SKUS if s[3] in ("A", "B")]
    # 按需求强度排序，优先动销SKU断货
    cand.sort(key=lambda s: -base_weekly(did, s[0]))
    picked = []
    wi = 0
    # 轮转选SKU，每SKU分配连续/分散断货周
    si = 0
    while len(picked) < n:
        sid = cand[si % len(cand)][0]
        # 该SKU已选周数<6才继续
        cur = sum(1 for x in picked if x[1] == sid)
        if cur >= 6:
            si += 1
            if si > len(cand) * 8:
                break
            continue
        w = (si * 3 + cur * 2 + DIDX[did]) % 8
        if (did, sid, w) not in [(a, b, c) for a, b, c in picked]:
            picked.append((did, sid, w))
        si += 1
        wi += 1
        if wi > 500:
            break
    for did2, sid, w in picked:
        STOCKOUTS.setdefault((did2, sid), set()).add(w)
assert sum(len(v) for v in STOCKOUTS.values()) == sum(d[6].get("stockout", 0) for d in DEALERS)

# ---------- 周度销售生成（平台后台口径） ----------
# sales[(did,sid)][w] = 件数 ; amt 同步
WEEK_SALES, WEEK_AMT = {}, {}
for d in DEALERS:
    did = d[0]
    for s in SKUS:
        sid = s[0]
        qs, am = [], []
        for w in range(8):
            if w in STOCKOUTS.get((did, sid), set()):
                q = 0
            else:
                raw = base_weekly(did, sid) * PW[w] * (0.82 + 0.36 * jitter(did, sid, w))
                q = max(0, int(raw))
            qs.append(q)
            am.append(money(D(q) * SKU_PRICE[sid]))
        WEEK_SALES[(did, sid)] = qs
        WEEK_AMT[(did, sid)] = am

# ---------- 退货 / 串货 / 断货事件 ----------
RET_REASONS = ["临期退货", "滞销退换", "破损退货", "渠道清退", "临期调换"]
RET_EVENTS, TRF_EVENTS, STK_EVENTS = [], [], []
rn = tn = sn = 0
# 退货：~58条，滞销/压货经销商退货更多
RET_PLAN = {"D-07": 12, "D-08": 12, "D-12": 9, "D-09": 6, "D-04": 5, "D-10": 4, "D-01": 3, "D-02": 2, "D-05": 2, "D-11": 2, "D-03": 1}
for did, cnt in RET_PLAN.items():
    for i in range(cnt):
        rn += 1
        # 偏向 C/B 类SKU退货
        sid = C_SKUS[(i * 2 + DIDX[did]) % len(C_SKUS)] if i % 3 != 2 else B_SKUS[(i + DIDX[did]) % len(B_SKUS)]
        q = 1 + (DIDX[did] * 3 + i * 5 + SIDX[sid]) % 5
        day_off = (i * 9 + DIDX[did] * 11 + SIDX[sid] * 3) % 56
        day = WEEK_START + timedelta(days=day_off)
        RET_EVENTS.append(dict(id=f"RT-{rn:04d}", did=did, sid=sid, day=day,
                               qty=q, amt=money(D(q) * SKU_PRICE[sid]),
                               reason=RET_REASONS[(i + DIDX[did] + SIDX[sid]) % len(RET_REASONS)],
                               status="已入账" if i % 4 else "待财务确认"))
# 串货：36条流出+36条流入（成对），经销商间调拨
TRF_PAIRS = [("D-08","D-02"),("D-09","D-01"),("D-08","D-11"),("D-12","D-07"),("D-09","D-05"),
             ("D-10","D-04"),("D-08","D-03"),("D-12","D-11"),("D-09","D-02"),("D-07","D-10"),
             ("D-05","D-06"),("D-08","D-09")]
TRF_N = 0
for pi, (src, dst) in enumerate(TRF_PAIRS):
    for j in range(3):
        TRF_N += 1
        sid = SKUS[(pi * 5 + j * 7) % 20][0]
        q = 6 + (pi * 13 + j * 17 + SIDX[sid]) % 22
        day_off = (pi * 13 + j * 11 + SIDX[sid] * 5) % 56
        day = WEEK_START + timedelta(days=day_off)
        amt = money(D(q) * SKU_PRICE[sid])
        TRF_EVENTS.append(dict(id=f"TR-{2*TRF_N-1:04d}", did=src, peer=dst, sid=sid, day=day,
                               qty=-q, amt=amt, note=f"串货流出至{dst}", status="已签收"))
        TRF_EVENTS.append(dict(id=f"TR-{2*TRF_N:04d}", did=dst, peer=src, sid=sid, day=day,
                               qty=q, amt=amt, note=f"串货流入自{src}", status="已签收"))
# 断货事件：与STOCKOUTS一致，每SKU每断货周一条
for (did, sid), ws in sorted(STOCKOUTS.items()):
    for w in sorted(ws):
        sn += 1
        ws_, we = WEEK_DATES[w]
        # 预估损失销量=该周"应有"销量（按基准需求估算）
        raw = base_weekly(did, sid) * PW[w]
        loss = max(1, int(raw * (0.9 + 0.3 * jitter(did, sid, w + 3))))
        STK_EVENTS.append(dict(id=f"SO-{sn:04d}", did=did, sid=sid, week=f"W{w+1}",
                               ws=ws_, we=we, loss=loss, amt=money(D(loss) * SKU_PRICE[sid]),
                               note="平台断货/缺货登记", status="已核实"))

# ---------- 期初/期末库存与三源数量 ----------
# 每(dealer,sku)：begin_inv, ship_qty(出库单), erp_in(ERP入库), end_inv(ERP期末)
# 恒等式（正常SKU严格成立）：end = begin + erp_in - T - return + transfer_net
# recon 异常SKU：end 施加扰动 δ → 推算销量≠平台销量 → 动销口径差异
# ship-in 差异：ship = erp_in + transit（在途/短少）
CELLS = []   # 240行，顺序=经销商×SKU
RET_Q = Counter(); TRF_Q = Counter()
for e in RET_EVENTS: RET_Q[(e["did"], e["sid"])] += e["qty"]
for e in TRF_EVENTS: TRF_Q[(e["did"], e["sid"])] += e["qty"]

# recon 异常SKU挑选：每个配置recon的经销商取n个SKU（B/C混合，避开已被stockout主导的）
RECON_BAD = {}
for d in DEALERS:
    did, cfg = d[0], d[6]
    n = cfg.get("recon", 0)
    if not n:
        continue
    pool = [s[0] for s in SKUS if s[3] in ("B", "C")]
    pool.sort(key=lambda sid: (DIDX[did] * 7 + SIDX[sid] * 3) % 20)
    RECON_BAD[did] = pool[:n]

# 生成库存参数
for d in DEALERS:
    did, cfg = d[0], d[6]
    for s in SKUS:
        sid = s[0]
        T = sum(WEEK_SALES[(did, sid)])
        R = RET_Q[(did, sid)]
        N = TRF_Q[(did, sid)]
        is_stale = "stale" in cfg and sid in C_SKUS
        # 期初库存：常规 cover≈0.55~0.85个期间销量；滞销经销商C类SKU大幅备货；压货经销商整体备货
        if is_stale:
            lo, hi = cfg.get("stale_cover", (6.0, 8.5))
            cover = lo + (hi - lo) * jitter(did, sid, 6)
        elif "cover" in cfg:
            lo, hi = cfg["cover"]
            cover = lo + (hi - lo) * jitter(did, sid, 6)
        else:
            cover = 0.55 + 0.30 * jitter(did, sid, 5)
        B = max(1, int(round(T * cover))) if T > 0 else max(1, int(round(8 + 30 * jitter(did, sid, 7))))
        # 滞销经销商的C类SKU销量压低（近零动销）→ 由呆滞判定兜底
        if is_stale:
            # 把该SKU期间销量视为已被压低的实际值：T已生成，呆滞由库存侧体现
            pass
        # ERP入库≈覆盖销量+库存变动
        I = max(0, int(round(T * (0.92 + 0.16 * jitter(did, sid, 8)))))
        # recon 异常：扰动量随T缩放(>3%容差)；负向改走期初虚增避免E=0截断掩盖
        delta = 0; bump = 0
        if sid in RECON_BAD.get(did, []):
            mag = max(3, int(round(T * (0.045 + 0.05 * jitter(did, sid, 11)))))
            if (DIDX[did] + SIDX[sid]) % 2 == 0:
                delta = mag                                # 期末偏高 → 推算销量偏低
            else:
                bump = mag                                 # 期初偏高 → 推算销量偏高
        E0 = B + I - T - R + N
        if E0 < 0:
            I += (-E0) + 2
            E0 = B + I - T - R + N
        E = max(0, E0 + delta)
        # 出库单发货量：正常=入库+小在途；recon SKU给大在途差（>5%容差）
        transit = int(jitter(did, sid, 9) * 3)               # 0~2件在途
        if sid in RECON_BAD.get(did, []) and SIDX[sid] % 3 == 0:
            transit = max(10, int(round(I * (0.07 + 0.06 * jitter(did, sid, 10)))))
        S = I + transit
        CELLS.append(dict(did=did, sid=sid, T=T, begin=B + bump, ship=S, erp_in=I,
                          end=E, ret=R, trf=N, delta=delta, bump=bump))

assert len(CELLS) == 240
# 全部组合平均库存>0（B≥1保证）
for c in CELLS:
    assert (c["begin"] + c["end"]) > 0
    assert c["erp_in"] >= 0 and c["end"] >= 0

# ---------- 汇总与断言 ----------
# 事件计数闭合
RET_N = len(RET_EVENTS); TRF_N2 = len(TRF_EVENTS); STK_N = len(STK_EVENTS)
assert STK_N == sum(d[6].get("stockout", 0) for d in DEALERS)
assert TRF_N2 == 72 and RET_N == 58
# 周销量闭合：每SKU 8周
for c in CELLS:
    assert sum(WEEK_SALES[(c["did"], c["sid"])]) == c["T"]
# 断货周销量=0
for (did, sid), ws in STOCKOUTS.items():
    for w in ws:
        assert WEEK_SALES[(did, sid)][w] == 0

# ---------- 经销商级指标（python预计算，与交付物公式同口径） ----------
CELL_MAP = {(c["did"], c["sid"]): c for c in CELLS}
def sku_avg(c): return D(c["begin"] + c["end"]) / 2
def sku_days(c):
    avg = sku_avg(c)
    return float(56 * avg / max(c["T"], 1))
def sku_stagnant(c):
    return (c["T"] == 0 and c["end"] > 0) or sku_days(c) > STAGNANT_DAYS

DEALER_METRICS = {}
for d in DEALERS:
    did = d[0]
    cells = [c for c in CELLS if c["did"] == did]
    sales = sum(c["T"] for c in cells)
    begin_t = sum(c["begin"] for c in cells)
    end_t = sum(c["end"] for c in cells)
    avg_t = sum(sku_avg(c) for c in cells)
    turn = D(sales) / avg_t if avg_t > 0 else D(0)
    days = float(56 * avg_t / sales) if sales > 0 else 0.0
    end_amt = sum(money(D(c["end"]) * SKU_COST[c["sid"]]) for c in cells)
    stag_cells = [c for c in cells if sku_stagnant(c)]
    stag_amt = sum(money(D(c["end"]) * SKU_COST[c["sid"]]) for c in stag_cells)
    stale_share = float(stag_amt / end_amt) if end_amt > 0 else 0.0
    stk_n = sum(1 for e in STK_EVENTS if e["did"] == did)
    stk_rate = stk_n / SKU_WEEK_TOTAL
    # 对账异常SKU数
    recon_bad = 0
    for c in cells:
        ship_diff = c["ship"] - c["erp_in"]
        ship_tol = max(SHIP_TOL_ABS, SHIP_TOL_RATE * max(c["ship"], c["erp_in"]))
        implied = c["begin"] + c["erp_in"] - c["end"] - c["ret"] + c["trf"]
        sales_diff = c["T"] - implied
        sales_tol = max(SALES_TOL_ABS, SALES_TOL_RATE * max(c["T"], implied))
        if abs(ship_diff) > ship_tol or abs(sales_diff) > sales_tol:
            recon_bad += 1
    risks = []
    if days > OVERSTOCK_DAYS: risks.append("压货")
    if stale_share > STALE_SHARE: risks.append("滞销")
    if stk_rate > STOCKOUT_RATE: risks.append("断货")
    if recon_bad >= RECON_ANOMALY_MIN: risks.append("数据缺失")
    severe = (len(risks) >= 3 or stk_rate > SEVERE_STOCKOUT or stale_share > SEVERE_STALE or days > SEVERE_DAYS)
    if severe: grade = "风险"
    elif risks: grade = "关注"
    elif (days <= TURN_EXCELLENT and stk_rate <= STOCKOUT_EXCELLENT and stale_share <= STALE_EXCELLENT): grade = "优秀"
    else: grade = "良好"
    DEALER_METRICS[did] = dict(sales=sales, begin=begin_t, end=end_t, avg=avg_t,
        turn=float(turn), days=days, end_amt=end_amt, stag_amt=stag_amt,
        stale_share=stale_share, stag_skus=len(stag_cells), stk_n=stk_n, stk_rate=stk_rate,
        recon_bad=recon_bad, risks=risks, grade=grade)

# 对账异常SKU数必须精确等于配置值（防容差掩盖）
for d in DEALERS:
    did = d[0]
    assert DEALER_METRICS[did]["recon_bad"] == len(RECON_BAD.get(did, [])), (did, DEALER_METRICS[did]["recon_bad"], RECON_BAD.get(did))

CNT_GRADE = Counter(m["grade"] for m in DEALER_METRICS.values())
CNT_RISK = Counter(r for m in DEALER_METRICS.values() for r in m["risks"])
print("dealers=12 skus=20 weeks=8 cells=240")
print("weekly_sales_rows=1920 events: stockout=%d return=%d transfer=%d" % (STK_N, RET_N, TRF_N2))
print("grades:", dict(CNT_GRADE))
print("risk types:", dict(CNT_RISK))
for did in DEALER_IDS:
    m = DEALER_METRICS[did]
    print(did, "sales=%d days=%.1f stale=%.4f stk=%.4f recon=%d risks=%s grade=%s" % (
        m["sales"], m["days"], m["stale_share"], m["stk_rate"], m["recon_bad"], "/".join(m["risks"]) or "无", m["grade"]))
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

# ---------- 供货单价与出库单辅助 ----------
SUPPLY = {s[0]: money(SKU_COST[s[0]] * D("1.22")) for s in SKUS}
IMPLIED = {}   # (did,sid) -> 库存推算销售出库（ERP口径）
for c in CELLS:
    IMPLIED[(c["did"], c["sid"])] = c["begin"] + c["erp_in"] - c["end"] - c["ret"] + c["trf"]

# ---------- attachments ----------
# 附件01：监控任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 经销商进销存月度监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）全国经销商网络"],["监控对象","12家经销商×20个核心母婴SKU×8周（2026-09-07至2026-10-31）进销存经营"],
 ["监控性质","常规全国月度监控：多源口径统一→周转/呆滞/断货指标→风险识别→健康度分级"],["报告基准日",REPORT_DATE.isoformat()],
 ["三类口径","经销商ERP库存台账、公司销售出库单、平台后台终端销售，须统一到经销商×SKU粒度"],
 ["事件范围","公司发货、经销商入库、终端销售、期末库存、退货、经销商间串货六类记录"],
 ["输出","经销商进销存月度监控报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"评估窗口与口径",f"{ENTITY} · 评估窗口与核算口径",["口径项","规则","说明"],[
 ["监控窗口",f"8个自然周（周一至周日）：{WEEK_DATES[0][0]}至{WEEK_DATES[-1][1]}，共{WINDOW_DAYS}天","W1=2026-09-07起每周滚动，W8止于2026-10-31"],
 ["期间销量","平台后台周销售合计（件）；断货周销量=0","终端动销口径，不含退货冲减"],
 ["库存恒等式","期末=期初+本期入库-期间销量-退货量+串货净额","经销商×SKU粒度逐格成立；推算销量=期初+入库-期末-退货+串货"],
 ["出入库差异","销售出库单数量-ERP本期入库数量=在途/短少","正常在途0~2件；差异超容差计为对账异常"],
 ["动销口径差异","平台期间销量-库存推算销量","绝对差>max(2,3%)计为数据缺失证据"],
 ["呆滞判定","SKU周转天数>180天，或期间销量=0且期末>0","按SKU粒度判定，再汇总经销商呆滞库存金额占比"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比保留6位小数"],["勾稽要求","周销量合计=期间销量；分项合计=合计；所有勾稽差必须为0"],
],[16,52,72])
sheet_table(wb,"阈值与分档标准",f"{ENTITY} · 预警阈值与健康度分档",["项目","阈值/界值","判定规则"],[
 ["库存周转天数","56×平均库存/期间销量","分子分母同经销商口径，单位天"],
 ["压货","周转天数>90天","触发压货风险；>120天为严重"],
 ["呆滞库存占比","呆滞SKU期末成本金额/全部SKU期末成本金额",">10%触发滞销风险；>20%严重"],
 ["断货率","断货SKU周数/(20SKU×8周=160)",">5%触发断货风险；>10%严重；≤2%为优秀界"],
 ["对账异常","库存推算销量与平台销量差异超容差，或出库-入库差异超容差","异常SKU数≥2 → 数据缺失风险"],
 ["发货-入库容差","max(2件,5%)","超出部分视为在途异常/短少"],
 ["动销口径容差","max(2件,3%)","超出部分视为数据缺失证据"],
 ["健康度评级","风险=满足严重条件或风险项≥3；关注=有风险项未达严重；优秀=周转≤45天且断货率≤2%且呆滞占比≤5%；其余=良好","互斥分档，先命中先判定"],
 ["周转率","期间销量/平均库存","单位：次/56天窗口"],["平均库存","(期初+期末)/2按SKU加总","不含在途与退货暂挂"]],
 [20,44,72])
wb.save(os.path.join(ATT,"附件01_监控任务书与口径规则.xlsx"))

# 附件02：经销商与SKU主数据
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"经销商主数据",f"{ENTITY} · 12家经销商主数据",
 ["经销商ID","经销商名称","区域","合作等级","ERP系统","规模参考系数"],
 [[d[0],d[1],d[2],d[3],d[4],float(d[5])] for d in DEALERS],
 [12,26,10,10,18,14],{6:'0.00'},
 ["规模参考系数为公司内部分级参考，不作为考核指标；ERP系统决定数据导出口径。"])
sheet_table(wb,"SKU主数据",f"{ENTITY} · 20个核心SKU主数据",
 ["SKU编码","SKU名称","品类","速度级","成本单价","供货单价","建议零售价"],
 [[s[0],s[1],s[2],s[3],f2(SKU_COST[s[0]]),f2(SUPPLY[s[0]]),f2(SKU_PRICE[s[0]])] for s in SKUS],
 [12,32,10,10,12,12,12],{5:NUM2,6:NUM2,7:NUM2},
 ["速度级A=高动销、B=中动销、C=长尾；供货单价=成本×1.22（公司供货口径）；建议零售价为终端指导价。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 主数据口径",["字段","说明"],[
 ["经销商ID","D-01至D-12，全国12家经销商唯一标识"],
 ["合作等级","战略/核心/成长/观察，反映公司资源投入分层"],
 ["ERP系统","经销商库存与单据系统来源：用友畅捷通T+、金蝶云星空、管家婆分销ERP、秦丝进销存、聚水潭、自研中台"],
 ["速度级","SKU动销分层：A类周转快、B类中等、C类长尾滞销高发"],
 ["成本单价","公司对经销商的核算成本（元/件）"],
 ["供货单价","销售出库单计价口径=成本×1.22"],
 ["建议零售价","平台终端销售额=销量×建议零售价（仅供金额参考）"],
 ["数据范围","本期为2026-09-07至2026-10-31共8周；期初库存为2026-09-07零时点库存"]],
 [16,110])
wb.save(os.path.join(ATT,"附件02_经销商与SKU主数据.xlsx"))

# 附件03：平台周销售明细 + 销售出库单
wb=openpyxl.Workbook(); wb.remove(wb.active)
sales_rows=[]
for d in DEALERS:
    did=d[0]
    for s in SKUS:
        sid=s[0]
        for w in range(8):
            q=WEEK_SALES[(did,sid)][w]
            ws_,we=WEEK_DATES[w]
            sales_rows.append([f"{did}|{sid}|W{w+1}",did,d[1],sid,s[1],f"W{w+1}",ws_,we,q,f2(WEEK_AMT[(did,sid)][w]),1 if w in STOCKOUTS.get((did,sid),set()) else 0])
sheet_table(wb,"平台周销售明细",f"{ENTITY} · 平台后台终端销售周明细（12店×20SKU×8周）",
 ["销售键","经销商ID","经销商名称","SKU编码","SKU名称","周次","周起","周止","销量(件)","销售额(元)","断货周标记"],
 sales_rows,[16,12,24,12,30,8,12,12,12,14,12],{7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:INT,10:NUM2,11:INT},
 ["断货周标记=1表示该SKU当周平台无货/断货（销量=0）；销售额=销量×建议零售价。"])
ship_rows=[]
for c in CELLS:
    d=DEALERS[DIDX[c["did"]]]; s=SKUS[SIDX[c["sid"]]]
    day=WEEK_START+timedelta(days=(DIDX[c["did"]]*11+SIDX[c["sid"]]*7+c["ship"]*3)%56)
    ship_rows.append([f"CK-{c['did']}-{c['sid']}",c["did"],d[1],c["sid"],s[1],day,c["ship"],f2(D(c["ship"])*SUPPLY[c["sid"]]),
                      "常规补货出库" if c["ship"]-c["erp_in"]<=2 else "在途差异待核"])
sheet_table(wb,"销售出库单",f"{ENTITY} · 公司销售出库单（经销商×SKU本期发货）",
 ["出库单号","经销商ID","经销商名称","SKU编码","SKU名称","出库日期","数量(件)","金额(元)","备注"],
 ship_rows,[20,12,24,12,30,12,12,14,18],{6:"yyyy-mm-dd",7:INT,8:NUM2},
 ["出库单数量为公司发货口径；与ERP本期入库数量之差为在途/短少，须按容差核对。"])
wb.save(os.path.join(ATT,"附件03_平台周销售与出库单.xlsx"))

# 附件04：ERP库存台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
erp_rows=[]
for c in CELLS:
    d=DEALERS[DIDX[c["did"]]]; s=SKUS[SIDX[c["sid"]]]
    implied=IMPLIED[(c["did"],c["sid"])]
    erp_rows.append([f"{c['did']}|{c['sid']}",c["did"],d[1],c["sid"],s[1],c["begin"],c["erp_in"],implied,c["ret"],c["trf"],c["end"],
                     "正常" if abs(implied-c["T"])<=max(SALES_TOL_ABS,SALES_TOL_RATE*max(c["T"],implied)) else "待核"])
sheet_table(wb,"ERP库存台账",f"{ENTITY} · 经销商ERP库存台账（期初/入库/推算销售/退货/串货/期末）",
 ["库存键","经销商ID","经销商名称","SKU编码","SKU名称","期初库存","本期入库","本期销售出库","退货量","串货净额","期末库存","核对状态"],
 erp_rows,[16,12,24,12,30,12,12,14,10,12,12,10],{6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT},
 ["本期销售出库=ERP按库存变动推算的动销；期末=期初+入库-销售出库-退货+串货净额；核对状态为系统标记，须与平台销量独立复核。"])
sheet_table(wb,"ERP口径说明",f"{ENTITY} · ERP库存口径",["字段","说明"],[
 ["期初库存","2026-09-07零时点经销商仓实物库存（件）"],
 ["本期入库","监控窗口内经销商ERP登记的采购入库数量（件）"],
 ["本期销售出库","ERP按期初+入库-期末-退货+串货推算的动销数量；与平台终端销量可能存在口径差"],
 ["退货量","窗口内经销商退回公司的商品数量（件），冲减库存"],
 ["串货净额","窗口内经销商间串货净流入量（件）；流出为负、流入为正"],
 ["期末库存","2026-10-31经销商仓实物库存（件）"],
 ["核对状态","系统按推算差异给出的初判标记，仅供参考，正式结论以三口径复算为准"]],
 [16,110])
wb.save(os.path.join(ATT,"附件04_ERP库存台账.xlsx"))

# 附件05：退货/串货/断货事件
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"退货记录",f"{ENTITY} · 经销商退货记录（{len(RET_EVENTS)}条）",
 ["退货单号","经销商ID","经销商名称","SKU编码","SKU名称","退货日期","数量(件)","金额(元)","退货原因","状态"],
 [[e["id"],e["did"],DEALERS[DIDX[e["did"]]][1],e["sid"],SKU_NAME[e["sid"]],e["day"],e["qty"],f2(e["amt"]),e["reason"],e["status"]] for e in RET_EVENTS],
 [14,12,24,12,30,12,10,12,14,14],{6:"yyyy-mm-dd",7:INT,8:NUM2},
 ["退货为经销商退回公司商品，冲减其库存；金额=数量×建议零售价。"])
sheet_table(wb,"串货记录",f"{ENTITY} · 经销商间串货记录（{len(TRF_EVENTS)}条腿）",
 ["串货单号","经销商ID","经销商名称","对端经销商","SKU编码","SKU名称","日期","数量(件，正=流入负=流出)","金额(元)","备注","状态"],
 [[e["id"],e["did"],DEALERS[DIDX[e["did"]]][1],e["peer"],e["sid"],SKU_NAME[e["sid"]],e["day"],e["qty"],f2(e["amt"]),e["note"],e["status"]] for e in TRF_EVENTS],
 [14,12,24,12,12,30,12,20,12,20,10],{7:"yyyy-mm-dd",8:INT,9:NUM2},
 ["每次串货生成一对记录：流出方负数、流入方正数；经销商×SKU串货净额=流入-流出绝对值合计。"])
sheet_table(wb,"断货登记",f"{ENTITY} · 平台断货/缺货登记（{len(STK_EVENTS)}条）",
 ["断货单号","经销商ID","经销商名称","SKU编码","SKU名称","断货周","周起","周止","预估损失销量(件)","损失金额(元)","登记来源","状态"],
 [[e["id"],e["did"],DEALERS[DIDX[e["did"]]][1],e["sid"],SKU_NAME[e["sid"]],e["week"],e["ws"],e["we"],e["loss"],f2(e["amt"]),e["note"],e["status"]] for e in STK_EVENTS],
 [14,12,24,12,30,10,12,12,18,14,18,10],{7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:INT,10:NUM2},
 ["断货周平台销量=0；预估损失销量按该SKU周基准需求估算，仅供影响评估参考。"])
sheet_table(wb,"事件口径",f"{ENTITY} · 事件口径说明",["事件类型","口径","对指标影响"],[
 ["退货","经销商退回公司商品；冲减期末库存；金额按零售价列示","计入库存恒等式-退货项；不冲减平台终端销量"],
 ["串货","经销商间非正常调拨；流出负/流入正；净额计入库存恒等式","可能造成区域供需失真，计入口径差异排查"],
 ["断货","平台后台登记的SKU周度无货；当周销量=0","断货率=断货SKU周数/160；损失销量为估算参考"],
 ["出库-入库差异","销售出库单数量-ERP入库数量","正常在途0~2件；超容差计为对账异常之一"],
 ["动销口径差异","平台期间销量-ERP推算销量","超max(2,3%)容差计为数据缺失证据"],
 ["金额口径","事件金额=数量×建议零售价；库存金额=期末×成本单价","两套金额口径并存，报告须分别标注"]],
 [16,56,72])
wb.save(os.path.join(ATT,"附件05_退货串货断货事件.xlsx"))
print("attachments saved:",sorted(os.listdir(ATT)))
# ---------- 公式期望值（与Excel IEEE754运算同序复算） ----------
def xsum(vals):
    s=0.0
    for v in vals: s+=float(v)
    return s
assert all(c["T"]>0 for c in CELLS)   # T=0会使days公式除零，数据已保证非零

# 每格公式期望
CX = {}   # (did,sid) -> dict
SALES_AMT_CELL = {}
for c in CELLS:
    key=(c["did"],c["sid"]); T=c["T"]
    avg=(c["begin"]+c["end"])/2
    days=(56.0*avg)/T
    stag=1 if ((T==0 and c["end"]>0) or days>STAGNANT_DAYS) else 0
    cost=float(SKU_COST[c["sid"]])
    eam=xl_round(c["end"]*cost,2)
    samt=0.0
    for w in range(8): samt+=float(WEEK_AMT[(c["did"],c["sid"])][w])
    implied=c["begin"]+c["erp_in"]-c["end"]-c["ret"]+c["trf"]
    sdif=T-implied
    stol=max(SALES_TOL_ABS,SALES_TOL_RATE*max(T,implied))
    phdif=c["ship"]-c["erp_in"]
    ptol=max(SHIP_TOL_ABS,SHIP_TOL_RATE*max(c["ship"],c["erp_in"]))
    recon=1 if (abs(sdif)>stol or abs(phdif)>ptol) else 0
    SALES_AMT_CELL[key]=samt
    CX[key]=dict(T=float(T),avg=avg,days=days,stag=stag,end_amt=eam,
                 stag_amt=eam if stag else 0.0,implied=implied,sdif=sdif,stol=stol,
                 phdif=phdif,ptol=ptol,recon=recon,sales_amt=samt,
                 begin=c["begin"],erp_in=c["erp_in"],end=c["end"],ret=c["ret"],trf=c["trf"],ship=c["ship"])

# 每经销商公式期望
DX = {}
RISK_ORDER=["压货","滞销","断货","数据缺失"]
for d in DEALERS:
    did=d[0]; cs=[c for c in CELLS if c["did"]==did]
    qty=xsum(int(c["T"]) for c in cs)
    amt=xsum(SALES_AMT_CELL[(c["did"],c["sid"])] for c in cs)
    bgin=xsum(c["begin"] for c in cs); einv=xsum(c["end"] for c in cs)
    av=xsum(CX[(c["did"],c["sid"])]["avg"] for c in cs)
    days=(56.0*av)/qty if qty else 0.0
    turn=qty/av if av else 0.0
    eamt=xsum(CX[(c["did"],c["sid"])]["end_amt"] for c in cs)
    samt=xsum(CX[(c["did"],c["sid"])]["stag_amt"] for c in cs)
    stale=samt/eamt if eamt else 0.0
    stk_n=sum(1 for e in STK_EVENTS if e["did"]==did)
    stk_rate=stk_n/SKU_WEEK_TOTAL
    recon=sum(CX[(c["did"],c["sid"])]["recon"] for c in cs)
    pflag=1 if days>OVERSTOCK_DAYS else 0
    qflag=1 if stale>STALE_SHARE else 0
    rflag=1 if stk_rate>STOCKOUT_RATE else 0
    sflag=1 if recon>=RECON_ANOMALY_MIN else 0
    trisk=pflag+qflag+rflag+sflag
    severe=(trisk>=3 or stk_rate>SEVERE_STOCKOUT or stale>SEVERE_STALE or days>SEVERE_DAYS)
    if severe: grade="风险"
    elif trisk>0: grade="关注"
    elif (days<=TURN_EXCELLENT and stk_rate<=STOCKOUT_EXCELLENT and stale<=STALE_EXCELLENT): grade="优秀"
    else: grade="良好"
    DX[did]=dict(qty=qty,amt=amt,begin=bgin,end=einv,avg=av,days=days,turn=turn,
                 eamt=eamt,samt=samt,stale=stale,stk_n=stk_n,stk_rate=stk_rate,
                 recon=recon,p=pflag,q=qflag,r=rflag,s=sflag,trisk=trisk,grade=grade)
    # 与DEALER_METRICS交叉验证（允许1e-9浮点差）
    m=DEALER_METRICS[did]
    assert abs(days-m["days"])<1e-6 and abs(stale-m["stale_share"])<1e-9 and recon==m["recon_bad"] and grade==m["grade"],did

# ---------- deliverable ----------
# ===== 监控说明（底稿快照：经销商12行 r7-18 / SKU20行 r22-41 / 库存参数240行 r45-284 / 退货58行 r288-345 / 串货72行 r349-420）=====
wb=openpyxl.Workbook(); wb.remove(wb.active)
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 监控计算底稿快照").font=TF; ws.merge_cells("A1:J1")
ws.cell(3,1,"本表为交付物复算公式唯一数据源：经销商主数据(7-18行)、SKU主数据(22-41行)、经销商×SKU库存参数(45-284行)、"
              "退货事件(288-345行)、串货事件(349-420行)；周销售明细见「周销售底稿」表1920行。口径见附件01。"
              "库存参数为经销商×SKU粒度输入：期初/入库/期末/退货/串货净额/出库单数量。"
              "推算销量=期初+入库-期末-退货+串货，由公式复算，不在本表预填。").font=NF
ws.merge_cells("A3:J3"); ws.row_dimensions[3].height=44
put(ws,5,1,"【经销商主数据】12家",bold=True); ws.merge_cells("A5:F5")
for j,h in enumerate(["经销商ID","经销商名称","区域","合作等级","ERP系统","规模参考系数"],1): put(ws,6,j,h,bold=True,fill=HDR)
for i,d in enumerate(DEALERS):
    r=7+i
    for j,v in enumerate([d[0],d[1],d[2],d[3],d[4],float(d[5])],1):
        put(ws,r,j,v,fmt=NUM2 if j==6 else None)
put(ws,20,1,"【SKU主数据】20个",bold=True); ws.merge_cells("A20:G20")
for j,h in enumerate(["SKU编码","SKU名称","品类","速度级","成本单价","供货单价","建议零售价"],1): put(ws,21,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS):
    r=22+i
    for j,v in enumerate([s[0],s[1],s[2],s[3],f2(SKU_COST[s[0]]),f2(SUPPLY[s[0]]),f2(SKU_PRICE[s[0]])],1):
        put(ws,r,j,v,fmt=NUM2 if j in (5,6,7) else None)
put(ws,43,1,"【经销商×SKU库存参数】240格",bold=True); ws.merge_cells("A43:I43")
for j,h in enumerate(["库存键","经销商ID","SKU编码","期初库存","本期入库","期末库存","退货量","串货净额","出库单数量"],1): put(ws,44,j,h,bold=True,fill=HDR)
for i,c in enumerate(CELLS):
    r=45+i
    for j,v in enumerate([f'{c["did"]}|{c["sid"]}',c["did"],c["sid"],c["begin"],c["erp_in"],c["end"],c["ret"],c["trf"],c["ship"]],1):
        put(ws,r,j,v,fmt=INT if j>=4 else None)
put(ws,286,1,"【退货事件快照】58条",bold=True); ws.merge_cells("A286:G286")
for j,h in enumerate(["退货单号","经销商ID","SKU编码","退货日期","数量","金额","退货原因"],1): put(ws,287,j,h,bold=True,fill=HDR)
for i,e in enumerate(RET_EVENTS):
    r=288+i
    for j,v in enumerate([e["id"],e["did"],e["sid"],e["day"],e["qty"],f2(e["amt"]),e["reason"]],1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==4 else NUM2 if j==6 else INT if j==5 else None)
put(ws,347,1,"【串货事件快照】72条（流出负/流入正）",bold=True); ws.merge_cells("A347:H347")
for j,h in enumerate(["串货单号","经销商ID","对端经销商","SKU编码","日期","数量","金额","备注"],1): put(ws,348,j,h,bold=True,fill=HDR)
for i,e in enumerate(TRF_EVENTS):
    r=349+i
    for j,v in enumerate([e["id"],e["did"],e["peer"],e["sid"],e["day"],e["qty"],f2(e["amt"]),e["note"]],1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==5 else NUM2 if j==7 else INT if j==6 else None)
autowidth(ws,[16,12,20,10,12,12,12,12,12,14,14,14,14,14,14,14,14,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A7"

# ===== 周销售底稿（1920行）=====
ws=wb.create_sheet("周销售底稿")
ws.cell(1,1,f"{ENTITY} · 平台后台周销售明细底稿（12店×20SKU×8周=1920行）").font=TF; ws.merge_cells("A1:G1")
ws.cell(3,1,"口径：平台后台终端销售；断货周标记=1表示该SKU当周无货销量=0；金额=销量×建议零售价；"
              "周序号1-8对应2026-09-07至2026-10-31八个自然周。数据取自附件03平台周销售明细。").font=NF
ws.merge_cells("A3:G3"); ws.row_dimensions[3].height=30
put(ws,5,1,"【平台周销售明细】1920行",bold=True); ws.merge_cells("A5:G5")
for j,h in enumerate(["销售键","经销商ID","SKU编码","周序号","销量","金额","断货周标记"],1): put(ws,6,j,h,bold=True,fill=HDR)
r=7
for d in DEALERS:
    did=d[0]
    for s in SKUS:
        sid=s[0]
        for w in range(8):
            q=WEEK_SALES[(did,sid)][w]
            put(ws,r,1,f"{did}|{sid}|W{w+1}"); put(ws,r,2,did); put(ws,r,3,sid)
            put(ws,r,4,w+1,fmt=INT); put(ws,r,5,q,fmt=INT); put(ws,r,6,f2(WEEK_AMT[(did,sid)][w]),fmt=NUM2)
            put(ws,r,7,1 if w in STOCKOUTS.get((did,sid),set()) else 0,fmt=INT)
            r+=1
assert r-7==1920
autowidth(ws,[18,12,12,10,10,14,12]); wrap_all(ws,1); ws.freeze_panes="A7"

# ===== 经销商×SKU明细（240行，22列）=====
ws=wb.create_sheet("经销商×SKU明细")
ws.cell(1,1,f"{ENTITY} · 经销商×SKU周转与对账明细（240格）").font=TF; ws.merge_cells("A1:V1")
ws.cell(3,1,"口径：期间销量=周销售底稿SUMIFS合计；平均库存=(期初+期末)/2；周转天数=56×平均库存/期间销量；"
              "呆滞=周转天数>180天；推算销量=期初+入库-期末-退货+串货；动销差异=期间销量-推算销量；"
              "出入库差异=出库单数量-本期入库；对账标记=任一差异超容差。成本取自监控说明SKU主数据。").font=NF
ws.merge_cells("A3:V3"); ws.row_dimensions[3].height=44
HDRS=["库存键","经销商ID","SKU编码","期间销量","期初库存","本期入库","期末库存","退货量","串货净额","出库单数量",
      "平均库存","周转天数","呆滞标记","期末成本金额","呆滞金额","推算销量","动销差异","动销容差","出入库差异","出入库容差","对账标记","期间销售额"]
for j,h in enumerate(HDRS,1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=40
WK_Q="'周销售底稿'!$E$7:$E$1926"; WK_B="'周销售底稿'!$B$7:$B$1926"; WK_C="'周销售底稿'!$C$7:$C$1926"
WK_A="'周销售底稿'!$F$7:$F$1926"
for i,c in enumerate(CELLS):
    r=5+i; br=45+i; key=(c["did"],c["sid"]); x=CX[key]
    put(ws,r,1,(f"='监控说明'!A{br}",f'{c["did"]}|{c["sid"]}'))
    put(ws,r,2,(f"='监控说明'!B{br}",c["did"]))
    put(ws,r,3,(f"='监控说明'!C{br}",c["sid"]))
    put(ws,r,4,(f"=SUMIFS({WK_Q},{WK_B},B{r},{WK_C},C{r})",x["T"]),fmt=INT)
    put(ws,r,5,(f"='监控说明'!D{br}",c["begin"]),fmt=INT)
    put(ws,r,6,(f"='监控说明'!E{br}",c["erp_in"]),fmt=INT)
    put(ws,r,7,(f"='监控说明'!F{br}",c["end"]),fmt=INT)
    put(ws,r,8,(f"='监控说明'!G{br}",c["ret"]),fmt=INT)
    put(ws,r,9,(f"='监控说明'!H{br}",c["trf"]),fmt=INT)
    put(ws,r,10,(f"='监控说明'!I{br}",c["ship"]),fmt=INT)
    put(ws,r,11,(f"=(E{r}+G{r})/2",x["avg"]),fmt=NUM2)
    put(ws,r,12,(f"=56*K{r}/D{r}",x["days"]),fmt=NUM2)
    put(ws,r,13,(f"=IF(OR(AND(D{r}=0,G{r}>0),L{r}>180),1,0)",x["stag"]),fmt=INT)
    put(ws,r,14,(f"=ROUND(G{r}*VLOOKUP(C{r},'监控说明'!$A$22:$G$41,5,FALSE),2)",x["end_amt"]),fmt=NUM2)
    put(ws,r,15,(f"=IF(M{r}=1,N{r},0)",x["stag_amt"]),fmt=NUM2)
    put(ws,r,16,(f"=E{r}+F{r}-G{r}-H{r}+I{r}",x["implied"]),fmt=INT)
    put(ws,r,17,(f"=D{r}-P{r}",x["sdif"]),fmt=INT)
    put(ws,r,18,(f"=MAX(2,0.03*MAX(D{r},P{r}))",x["stol"]),fmt='0.00')
    put(ws,r,19,(f"=J{r}-F{r}",x["phdif"]),fmt=INT)
    put(ws,r,20,(f"=MAX(2,0.05*MAX(J{r},F{r}))",x["ptol"]),fmt='0.00')
    put(ws,r,21,(f"=IF(OR(ABS(Q{r})>R{r},ABS(S{r})>T{r}),1,0)",x["recon"]),fmt=INT)
    put(ws,r,22,(f"=SUMIFS({WK_A},{WK_B},B{r},{WK_C},C{r})",x["sales_amt"]),fmt=NUM2)
autowidth(ws,[16,12,12,12,12,12,12,10,10,12,12,10,10,14,12,12,10,10,12,10,10,14]); wrap_all(ws,1); ws.freeze_panes="A5"

# ===== 三源口径对账（240行，引用明细）=====
ws=wb.create_sheet("三源口径对账")
ws.cell(1,1,f"{ENTITY} · 三源口径对账表（平台销量 vs ERP推算销量 vs 出库-入库）").font=TF; ws.merge_cells("A1:M1")
ws.cell(3,1,"口径：平台销量=周销售底稿合计；ERP推算销量=期初+入库-期末-退货+串货；出库数量=销售出库单；"
              "ERP入库=本期入库；动销差异=平台-推算；出入库差异=出库-入库；对账标记=任一差异超容差"
              "（动销容差max(2,3%)，出入库容差max(2,5%)）。差异行即数据缺失排查线索。").font=NF
ws.merge_cells("A3:M3"); ws.row_dimensions[3].height=44
for j,h in enumerate(["库存键","经销商ID","SKU编码","平台销量","ERP推算销量","动销差异","动销容差","出库数量","ERP入库","出入库差异","出入库容差","对账标记","判定说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=32
MX="'经销商×SKU明细'!"
for i,c in enumerate(CELLS):
    r=5+i; mr=5+i; x=CX[(c["did"],c["sid"])]
    put(ws,r,1,(f"={MX}A{mr}",f'{c["did"]}|{c["sid"]}'))
    put(ws,r,2,(f"={MX}B{mr}",c["did"]))
    put(ws,r,3,(f"={MX}C{mr}",c["sid"]))
    put(ws,r,4,(f"={MX}D{mr}",x["T"]),fmt=INT)
    put(ws,r,5,(f"={MX}P{mr}",x["implied"]),fmt=INT)
    put(ws,r,6,(f"={MX}Q{mr}",x["sdif"]),fmt=INT)
    put(ws,r,7,(f"={MX}R{mr}",x["stol"]),fmt='0.00')
    put(ws,r,8,(f"={MX}J{mr}",c["ship"]),fmt=INT)
    put(ws,r,9,(f"={MX}F{mr}",c["erp_in"]),fmt=INT)
    put(ws,r,10,(f"={MX}S{mr}",x["phdif"]),fmt=INT)
    put(ws,r,11,(f"={MX}T{mr}",x["ptol"]),fmt='0.00')
    put(ws,r,12,(f"={MX}U{mr}",x["recon"]),fmt=INT)
    sb = abs(x["sdif"])>x["stol"]; pb = abs(x["phdif"])>x["ptol"]
    note = "口径一致" if not (sb or pb) else ("动销口径差异+出入库差异" if (sb and pb) else ("动销口径差异" if sb else "出入库差异"))
    put(ws,r,13,note)
autowidth(ws,[16,12,12,11,12,10,10,10,10,12,10,10,18]); wrap_all(ws,1); ws.freeze_panes="A5"

# ===== 经销商健康度（12行，23列）=====
ws=wb.create_sheet("经销商健康度")
ws.cell(1,1,f"{ENTITY} · 经销商健康度月度监控明细（12家）").font=TF; ws.merge_cells("A1:W1")
ws.cell(3,1,"口径：指标均按经销商×SKU明细SUMIFS/COUNTIFS汇总；周转天数=56×平均库存/期间销量；呆滞占比=呆滞SKU期末成本金额/全部期末成本金额；"
              "断货率=断货SKU周数/160；对账异常=对账标记=1的SKU数；评级规则见口径与阈值表。").font=NF
ws.merge_cells("A3:W3"); ws.row_dimensions[3].height=44
HDRS=["经销商ID","经销商名称","区域","合作等级","ERP系统","期间销量(件)","期间销售额(元)","期初库存","期末库存","平均库存",
      "周转天数","周转率","呆滞占比","断货率","对账异常SKU数","压货","滞销","断货","数据缺失","风险项数","健康度评级","主要风险","建议动作"]
for j,h in enumerate(HDRS,1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=44
MXD="'经销商×SKU明细'!"; WKS="'周销售底稿'!"
SUGGEST={"压货":"控制新货投放与再订货，制定呆滞消化方案（搭赠/促销/调拨），30天内复测周转天数",
         "滞销":"对呆滞SKU启动退换清退或临期处理，压降呆滞库存占比至10%以下",
         "断货":"排查供应链与平台库存同步，优先恢复A类SKU现货，复核断货SKU周恢复情况",
         "数据缺失":"核对ERP/出库单/平台三口径差异SKU，补录或更正台账，复核推算销量"}
OWNER={"压货":"区域销售经理","滞销":"经销商运营专员","断货":"销售运营","数据缺失":"渠道数据分析师"}
for i,d in enumerate(DEALERS):
    did=d[0]; r=5+i; x=DX[did]; hr=7+i
    put(ws,r,1,(f"='监控说明'!A{hr}",did))
    put(ws,r,2,(f"='监控说明'!B{hr}",d[1]))
    put(ws,r,3,(f"='监控说明'!C{hr}",d[2]))
    put(ws,r,4,(f"='监控说明'!D{hr}",d[3]))
    put(ws,r,5,(f"='监控说明'!E{hr}",d[4]))
    put(ws,r,6,(f"=SUMIFS({MXD}$D$5:$D$244,{MXD}$B$5:$B$244,A{r})",x["qty"]),fmt=INT)
    put(ws,r,7,(f"=SUMIFS({MXD}$V$5:$V$244,{MXD}$B$5:$B$244,A{r})",x["amt"]),fmt=NUM2)
    put(ws,r,8,(f"=SUMIFS({MXD}$E$5:$E$244,{MXD}$B$5:$B$244,A{r})",x["begin"]),fmt=INT)
    put(ws,r,9,(f"=SUMIFS({MXD}$G$5:$G$244,{MXD}$B$5:$B$244,A{r})",x["end"]),fmt=INT)
    put(ws,r,10,(f"=SUMIFS({MXD}$K$5:$K$244,{MXD}$B$5:$B$244,A{r})",x["avg"]),fmt=NUM2)
    put(ws,r,11,(f"=56*J{r}/F{r}",x["days"]),fmt=NUM2)
    put(ws,r,12,(f"=F{r}/J{r}",x["turn"]),fmt='0.0000')
    put(ws,r,13,(f"=SUMIFS({MXD}$O$5:$O$244,{MXD}$B$5:$B$244,A{r})/SUMIFS({MXD}$N$5:$N$244,{MXD}$B$5:$B$244,A{r})",x["stale"]),fmt=PCT6)
    put(ws,r,14,(f"=COUNTIFS({WKS}$G$7:$G$1926,1,{WKS}$B$7:$B$1926,A{r})/160",x["stk_rate"]),fmt=PCT6)
    put(ws,r,15,(f"=COUNTIFS({MXD}$U$5:$U$244,1,{MXD}$B$5:$B$244,A{r})",x["recon"]),fmt=INT)
    put(ws,r,16,(f"=IF(K{r}>90,1,0)",x["p"]),fmt=INT)
    put(ws,r,17,(f"=IF(M{r}>0.1,1,0)",x["q"]),fmt=INT)
    put(ws,r,18,(f"=IF(N{r}>0.05,1,0)",x["r"]),fmt=INT)
    put(ws,r,19,(f"=IF(O{r}>=2,1,0)",x["s"]),fmt=INT)
    put(ws,r,20,(f"=SUM(P{r}:S{r})",x["trisk"]),fmt=INT)
    put(ws,r,21,(f'=IF(OR(T{r}>=3,N{r}>0.1,M{r}>0.2,K{r}>120),"风险",IF(T{r}>0,"关注",IF(AND(K{r}<=45,N{r}<=0.02,M{r}<=0.05),"优秀","良好")))',x["grade"]))
    risks=DEALER_METRICS[did]["risks"]
    put(ws,r,22,"/".join(risks) if risks else "无")
    put(ws,r,23,"；".join(SUGGEST[t] for t in RISK_ORDER if t in risks) if risks else "保持现行动销与库存政策，纳入下月常规监控")
autowidth(ws,[12,24,10,10,16,12,14,12,12,12,10,10,10,10,14,8,8,8,10,10,10,16,60]); wrap_all(ws,1); ws.freeze_panes="A5"

# ===== 风险清单 =====
risk_rows=[]
for d in DEALERS:
    did=d[0]; m=DEALER_METRICS[did]; hr=5+DIDX[did]
    for t in RISK_ORDER:
        if t not in m["risks"]: continue
        colmap={"压货":("K","库存周转天数","周转天数>90天（>120天严重）",NUM2),
                "滞销":("M","呆滞库存占比","占比>10%（>20%严重）",PCT6),
                "断货":("N","断货率","断货率>5%（>10%严重）",PCT6),
                "数据缺失":("O","对账异常SKU数","异常SKU≥2个",INT)}[t]
        risk_rows.append([did,d[1],t,colmap[1],colmap[2],colmap[0],hr,m["grade"],SUGGEST[t],OWNER[t]])
ws=wb.create_sheet("风险清单")
ws.cell(1,1,f"{ENTITY} · 经销商经营风险清单（{len(risk_rows)}项）").font=TF; ws.merge_cells("A1:J1")
ws.cell(3,1,"每行一个经销商×风险类型；当前值引用「经销商健康度」对应指标格；严重度按经销商评级判定。"
              "风险类型互不重叠，合计数与健康度表风险项数合计一致。").font=NF
ws.merge_cells("A3:J3"); ws.row_dimensions[3].height=30
for j,h in enumerate(["序号","经销商ID","经销商名称","风险类型","触发指标","当前值","阈值","严重度","建议动作","责任岗位"],1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=30
FMTV={"K":NUM2,"M":PCT6,"N":PCT6,"O":INT}
for i,(did,name,t,metric,thresh,col,hr,grade,sug,owner) in enumerate(risk_rows):
    r=5+i; x=DX[did]
    put(ws,r,1,i+1,fmt=INT)
    put(ws,r,2,(f"='经销商健康度'!A{hr}",did))
    put(ws,r,3,(f"='经销商健康度'!B{hr}",name))
    put(ws,r,4,t); put(ws,r,5,metric)
    val={"K":x["days"],"M":x["stale"],"N":x["stk_rate"],"O":x["recon"]}[col]
    put(ws,r,6,(f"='经销商健康度'!{col}{hr}",val),fmt=FMTV[col])
    put(ws,r,7,thresh); put(ws,r,8,"严重" if grade=="风险" else "一般"); put(ws,r,9,sug); put(ws,r,10,owner)
autowidth(ws,[8,12,24,12,16,12,26,10,60,14]); wrap_all(ws,1); ws.freeze_panes="A5"
# ===== 监控总览 =====
ws=wb.create_sheet("监控总览")
ws.cell(1,1,f"{ENTITY} · 经销商进销存月度监控总览（{REPORT_DATE.isoformat()}基准）").font=TF; ws.merge_cells("A1:F1")
ws.cell(3,1,"监控窗口：2026-09-07至2026-10-31共8周56天；覆盖12家经销商×20个核心SKU；"
              "三类口径（ERP库存台账/销售出库单/平台后台周销售）已统一至经销商×SKU粒度复算。"
              "本表汇总指标由「经销商健康度」「经销商×SKU明细」「周销售底稿」公式实时汇总。").font=NF
ws.merge_cells("A3:F3"); ws.row_dimensions[3].height=44
put(ws,5,1,"【关键指标】",bold=True); ws.merge_cells("A5:F5")
for j,h in enumerate(["项目","数值","口径/说明"],1): put(ws,6,j,h,bold=True,fill=HDR)
HD="'经销商健康度'!"; MX="'经销商×SKU明细'!"; WK="'周销售底稿'!"; SN="'监控说明'!"
ov=[
 ("经销商数",(f"=COUNTA({HD}$A$5:$A$16)",12),INT,"全国经销商全覆盖"),
 ("SKU数",(f"=COUNTA({SN}$A$22:$A$41)",20),INT,"核心母婴SKU"),
 ("周数",(f"=MAX({WK}$D$7:$D$1926)",8),INT,"自然周W1-W8"),
 ("监控窗口天数",56,INT,"8周×7天=56天"),
 ("SKU周总数/经销商",(f"=B8*B9",SKU_WEEK_TOTAL),INT,"断货率分母=20×8=160"),
 ("期间销量合计(件)",(f"=SUM({HD}$F$5:$F$16)",xsum(x["qty"] for x in DX.values())),INT,"平台终端销售合计"),
 ("期间销售额合计(元)",(f"=SUM({HD}$G$5:$G$16)",xsum(x["amt"] for x in DX.values())),NUM2,"销量×建议零售价"),
 ("期初库存合计(件)",(f"=SUM({HD}$H$5:$H$16)",xsum(x["begin"] for x in DX.values())),INT,"2026-09-07零时点"),
 ("期末库存合计(件)",(f"=SUM({HD}$I$5:$I$16)",xsum(x["end"] for x in DX.values())),INT,"2026-10-31零时点"),
 ("平均库存合计(件)",(f"=SUM({HD}$J$5:$J$16)",xsum(x["avg"] for x in DX.values())),NUM2,"Σ(期初+期末)/2"),
 ("综合周转天数",(f"=56*B16/B12",(56.0*xsum(x["avg"] for x in DX.values()))/xsum(x["qty"] for x in DX.values())),NUM2,"56×总平均库存/总销量"),
 ("期末库存成本金额(元)",(f"=SUM({MX}$N$5:$N$244)",xsum(CX[k]["end_amt"] for k in CX)),NUM2,"期末×成本单价"),
 ("呆滞SKU期末金额(元)",(f"=SUM({MX}$O$5:$O$244)",xsum(CX[k]["stag_amt"] for k in CX)),NUM2,"呆滞判定SKU期末成本"),
 ("全网呆滞占比",(f"=B19/B18",xsum(CX[k]["stag_amt"] for k in CX)/xsum(CX[k]["end_amt"] for k in CX)),PCT6,"呆滞金额/期末成本金额"),
 ("对账异常SKU总数",(f"=SUM({HD}$O$5:$O$16)",sum(x["recon"] for x in DX.values())),INT,"三口径差异超容差SKU数"),
 ("断货SKU周总数",(f"=COUNTIFS({WK}$G$7:$G$1926,1)",STK_N),INT,"平台断货登记周数"),
 ("退货事件数",(f"=COUNTA({SN}$A$288:$A$345)",len(RET_EVENTS)),INT,"经销商退回公司"),
 ("串货事件腿数",(f"=COUNTA({SN}$A$349:$A$420)",len(TRF_EVENTS)),INT,"流出+流入成对记录"),
]
r=7
for name,val,fmt,note in ov:
    put(ws,r,1,name)
    if isinstance(val,tuple): put(ws,r,2,(val[0],val[1]),fmt=fmt)
    else: put(ws,r,2,val,fmt=fmt)
    put(ws,r,3,note); ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)
    r+=1
put(ws,26,1,"【健康度分布】",bold=True); ws.merge_cells("A26:F26")
for j,h in enumerate(["健康度评级","经销商数","占比"],1): put(ws,27,j,h,bold=True,fill=HDR)
GRADE_ORDER=["优秀","良好","关注","风险"]
for k,g in enumerate(GRADE_ORDER):
    rr=28+k; cnt=sum(1 for x in DX.values() if x["grade"]==g)
    put(ws,rr,1,g); put(ws,rr,2,(f"=COUNTIF({HD}$U$5:$U$16,A{rr})",cnt),fmt=INT); put(ws,rr,3,(f"=B{rr}/12",cnt/12),fmt=PCT6)
put(ws,33,1,"【风险类型分布】",bold=True); ws.merge_cells("A33:F33")
for j,h in enumerate(["风险类型","涉及经销商数","占比"],1): put(ws,34,j,h,bold=True,fill=HDR)
RISK_COL={"压货":"P","滞销":"Q","断货":"R","数据缺失":"S"}
for k,t in enumerate(RISK_ORDER):
    rr=35+k; col=RISK_COL[t]; cnt=sum(x[{"压货":"p","滞销":"q","断货":"r","数据缺失":"s"}[t]] for x in DX.values())
    put(ws,rr,1,t); put(ws,rr,2,(f"=SUM({HD}${col}$5:${col}$16)",cnt),fmt=INT); put(ws,rr,3,(f"=B{rr}/12",cnt/12),fmt=PCT6)
notes=["评级规则：风险=风险项≥3或断货率>10%或呆滞占比>20%或周转天数>120；关注=有风险项未达严重；"
       "优秀=周转天数≤45且断货率≤2%且呆滞占比≤5%；其余=良好。评级互斥。",
       "风险类型：压货=周转天数>90；滞销=呆滞占比>10%；断货=断货率>5%；数据缺失=对账异常SKU≥2。",
       "三口径：平台后台周销售（终端动销）、ERP库存台账（期初/入库/期末/推算销量）、销售出库单（公司发货）。"
       "动销口径差异=平台销量-ERP推算销量，容差max(2,3%)；出入库差异=出库-入库，容差max(2,5%)。",
       "金额口径：销售额=销量×建议零售价；库存金额=期末×成本单价；事件金额=数量×建议零售价。",
       f"本报告基准日{REPORT_DATE.isoformat()}，监控窗口{WEEK_DATES[0][0]}至{WEEK_DATES[-1][1]}已全部关闭；"
       "下月常规监控沿用同一口径与阈值。"]
for k,n in enumerate(notes,40):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[22,16,16,60]); wrap_all(ws,1); ws.freeze_panes="A7"

# ===== 口径与阈值 =====
ws=wb.create_sheet("口径与阈值")
ws.cell(1,1,f"{ENTITY} · 监控口径与阈值速查").font=TF; ws.merge_cells("A1:D1")
put(ws,3,1,"【监控参数】",bold=True); ws.merge_cells("A3:D3")
for j,h in enumerate(["参数","数值","单位","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
params=[("监控经销商数",12,"家","全国经销商全覆盖"),("核心SKU数",20,"个","母婴高动销+长尾组合"),
        ("监控周数",8,"周","自然周W1-W8"),("监控窗口天数",56,"天","8×7"),
        ("SKU周总数/经销商",SKU_WEEK_TOTAL,"SKU·周","断货率分母"),
        ("SKU周转天数呆滞界",STAGNANT_DAYS,"天",">180天判呆滞"),
        ("压货界/严重界",f"{OVERSTOCK_DAYS}/{SEVERE_DAYS}","天",">90触发，>120严重"),
        ("呆滞占比界/严重界",f"{STALE_SHARE*100:.0f}%/{SEVERE_STALE*100:.0f}%","占比",">10%触发，>20%严重"),
        ("断货率界/严重界/优秀界",f"{STOCKOUT_RATE*100:.0f}%/{SEVERE_STOCKOUT*100:.0f}%/{STOCKOUT_EXCELLENT*100:.0f}%","断货率",">5%触发，>10%严重，≤2%优秀"),
        ("对账异常界",RECON_ANOMALY_MIN,"个SKU","动销或出入库差异超容差SKU数≥2"),
        ("动销口径容差","max(2,3%)","件","平台销量-ERP推算销量"),
        ("出入库容差","max(2,5%)","件","出库单-ERP入库"),
        ("优秀周转天数界",TURN_EXCELLENT,"天","评级优秀需周转≤45天"),
        ("呆滞占比优秀界",f"{STALE_EXCELLENT*100:.0f}%","占比","评级优秀需呆滞占比≤5%")]
r=5
for p in params:
    for j,v in enumerate(p,1): put(ws,r,j,v)
    r+=1
put(ws,r+1,1,"【SKU速度分布】",bold=True); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=4)
for j,h in enumerate(["速度级","SKU数","占比","说明"],1): put(ws,r+2,j,h,bold=True,fill=HDR)
for k,sp in enumerate(["A","B","C"]):
    rr=r+3+k; cnt=len(A_SKUS) if sp=="A" else len(B_SKUS) if sp=="B" else len(C_SKUS)
    put(ws,rr,1,sp); put(ws,rr,2,(f"=COUNTIF('监控说明'!$D$22:$D$41,A{rr})",cnt),fmt=INT)
    put(ws,rr,3,(f"=B{rr}/20",cnt/20),fmt=PCT6)
    put(ws,rr,4,{"A":"高动销：纸尿裤/奶粉/湿巾棉柔巾","B":"中动销：纸品/喂养/服饰","C":"长尾：护理/服饰滞销高发"}[sp])
put(ws,r+8,1,"【评级规则】",bold=True); ws.merge_cells(start_row=r+8,start_column=1,end_row=r+8,end_column=4)
grade_rules=[("风险","风险项≥3，或断货率>10%，或呆滞占比>20%，或周转天数>120","需专项整改"),
             ("关注","存在风险项但未达严重条件","纳入下月重点观察"),
             ("优秀","周转天数≤45且断货率≤2%且呆滞占比≤5%","标杆经销商"),
             ("良好","不满足优秀且无风险项","常规维护")]
for j,h in enumerate(["评级","条件","处置"],1): put(ws,r+9,j,h,bold=True,fill=HDR)
for k,(g,c,act) in enumerate(grade_rules):
    rr=r+10+k
    for j,v in enumerate([g,c,act],1): put(ws,rr,j,v)
put(ws,r+16,1,"【数据口径】",bold=True); ws.merge_cells(start_row=r+16,start_column=1,end_row=r+16,end_column=4)
for j,h in enumerate(["口径","定义","容差/精度","备注"],1): put(ws,r+17,j,h,bold=True,fill=HDR)
calibers=[("期间销量","平台后台8周销量合计","—","断货周销量=0"),
          ("平均库存","Σ(期初+期末)/2按SKU加总","—","不含在途与退货暂挂"),
          ("周转天数","56×平均库存/期间销量","—","分子分母同店口径"),
          ("周转率","期间销量/平均库存","—","次/56天窗口"),
          ("呆滞库存占比","呆滞SKU期末成本金额/全部期末成本金额","金额2位小数","占比6位小数"),
          ("断货率","断货SKU周数/(20×8=160)","—","平台断货登记"),
          ("动销口径差异","平台销量-ERP推算销量","max(2,3%)","超容差=数据缺失证据"),
          ("出入库差异","出库单数量-ERP本期入库","max(2,5%)","正常在途0~2件"),
          ("推算销量","期初+入库-期末-退货+串货净额","—","库存恒等式反推")]
for k,row in enumerate(calibers):
    rr=r+18+k
    for j,v in enumerate(row,1): put(ws,rr,j,v)
autowidth(ws,[24,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A5"

# ===== 统计与核验 =====
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期末/期望","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN2="'监控说明'!"; MX2="'经销商×SKU明细'!"; HD2="'经销商健康度'!"; WK2="'周销售底稿'!"; TL="'监控总览'!"; RK="'风险清单'!"
# 预计算若干期望
tot_stag=sum(CX[k]["stag"] for k in CX)
tot_phdif=sum(CX[k]["phdif"] for k in CX)
tr_sum_cells=sum(c["trf"] for c in CELLS)
tr_sum_events=sum(e["qty"] for e in TRF_EVENTS)
ret_sum_cells=sum(c["ret"] for c in CELLS)
ret_sum_events=sum(e["qty"] for e in RET_EVENTS)
v_total=xsum(CX[k]["sales_amt"] for k in CX)
w_total=xsum(float(WEEK_AMT[(d[0],s[0])][w]) for d in DEALERS for s in SKUS for w in range(8))
amt_diff=v_total-w_total
grade_total=sum(sum(1 for x in DX.values() if x["grade"]==g) for g in GRADE_ORDER)
risk_total=sum(x["trisk"] for x in DX.values())
assert grade_total==12 and risk_total==len(risk_rows)==15
stats_rows=[
 ("经销商覆盖数",(f"=COUNTA({HD2}$A$5:$A$16)",12),"12家经销商全覆盖"),
 ("SKU明细行数",(f"=COUNTA({MX2}$A$5:$A$244)",240),"经销商×SKU=12×20"),
 ("周销售明细行数",(f"=COUNTA({WK2}$A$7:$A$1926)",1920),"12店×20SKU×8周"),
 ("库存参数行数",(f"=COUNTA({SN2}$A$45:$A$284)",240),"底稿库存参数"),
 ("退货事件数",(f"=COUNTA({SN2}$A$288:$A$345)",len(RET_EVENTS)),"退货记录"),
 ("串货事件腿数",(f"=COUNTA({SN2}$A$349:$A$420)",len(TRF_EVENTS)),"流出+流入成对"),
 ("断货周数",(f"=COUNTIFS({WK2}$G$7:$G$1926,1)",STK_N),"断货周标记=1计数"),
 ("销量闭合差",(f"=ROUND(SUM({MX2}$D$5:$D$244)-SUM({WK2}$E$7:$E$1926),6)",0.0),"SKU销量合计=周销量合计，差=0"),
 ("销售额闭合差",(f"=ROUND(SUM({MX2}$V$5:$V$244)-SUM({WK2}$F$7:$F$1926),2)",xl_round(amt_diff,2)),"两级汇总顺序不同，四舍五入后差=0"),
 ("对账异常闭合差",(f"=COUNTIF({MX2}$U$5:$U$244,1)-SUM({HD2}$O$5:$O$16)",0),"明细对账标记数=健康度异常SKU数合计"),
 ("等级分布合计",(f"=SUM({TL}$B$28:$B$31)",grade_total),"四档评级互斥合计=12"),
 ("风险类型合计",(f"=SUM({HD2}$P$5:$P$16)+SUM({HD2}$Q$5:$Q$16)+SUM({HD2}$R$5:$R$16)+SUM({HD2}$S$5:$S$16)",risk_total),"四类风险项合计=风险清单行数"),
 ("风险清单行数",(f"=COUNTA({RK}$A$5:$A$19)",len(risk_rows)),"经销商×风险类型明细"),
 ("呆滞SKU数",(f"=SUM({MX2}$M$5:$M$244)",tot_stag),"周转天数>180天SKU格数"),
 ("退货量闭合差",(f"=ROUND(SUM({SN2}$G$45:$G$284)-SUM({SN2}$E$288:$E$345),0)",0),"库存参数退货合计=退货事件数量合计"),
 ("串货净额合计",(f"=SUM({SN2}$H$45:$H$284)",tr_sum_cells),"经销商×SKU串货净额合计(应≈0)"),
 ("串货事件净额合计",(f"=SUM({SN2}$F$349:$F$420)",tr_sum_events),"流出负+流入正合计(应=0)"),
 ("串货口径差",(f"=ROUND(SUM({SN2}$H$45:$H$284)-SUM({SN2}$F$349:$F$420),0)",0),"两口径净额一致"),
 ("在途差异合计",(f"=SUM({MX2}$S$5:$S$244)",tot_phdif),"出库-入库差异合计（在途/短少）"),
 ("全网呆滞占比复核",(f"=ROUND(SUM({MX2}$O$5:$O$244)/SUM({MX2}$N$5:$N$244),6)",xl_round(xsum(CX[k]["stag_amt"] for k in CX)/xsum(CX[k]["end_amt"] for k in CX),6)),"呆滞金额/期末成本金额"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,5):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：周销量合计=期间销量；分项合计=合计；所有差异必须为0（销售额闭合允许±0.01舍入）。",
 "对账异常=平台销量与ERP推算销量差异超max(2,3%)，或出库与入库差异超max(2,5%)；异常SKU≥2判数据缺失。",
 "呆滞判定在SKU粒度：周转天数>180天或期间销量=0且期末>0；经销商呆滞占比按期末成本金额加权。",
 "断货周平台销量=0；断货率分母固定160（20SKU×8周）；预估损失销量仅供参考不计入指标。",
 f"本报告基准日{REPORT_DATE.isoformat()}；全部数据取自附件01-05，经公式独立复算。"]
for k,n in enumerate(notes,26):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,64]); wrap_all(ws,1); ws.freeze_panes="A5"

# ---------- save + readback validation ----------
DELIVERABLE_NAME="经销商进销存月度监控报告.xlsx"
path=os.path.join(DEL,DELIVERABLE_NAME)
formula_count=len(EXPECT)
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
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# 抽查关键结果回读
hd=wv["经销商健康度"]
read_grades={hd.cell(5+i,1).value:hd.cell(5+i,21).value for i in range(12)}
assert set(read_grades.values())==set(DX[d]["grade"] for d in DEALER_IDS)
assert abs(float(hd.cell(5,11).value)-DX["D-01"]["days"])<1e-6
assert abs(float(wv["监控总览"]["B12"].value)-xsum(x["qty"] for x in DX.values()))<1e-6
assert wv["监控总览"]["B28"].value==sum(1 for x in DX.values() if x["grade"]=="优秀")
assert abs(float(wv["监控总览"]["B20"].value)-xsum(CX[k]["stag_amt"] for k in CX)/xsum(CX[k]["end_amt"] for k in CX))<1e-9
# XML缓存存在性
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
print("saved",path,"sheets=",len(wb.sheetnames),"formulas=",formula_count,"cached=",cached,"sem_err=",formula_semantics_max_error)
# ---------- stats.json ----------
TODAY=date.today().isoformat()
TOT_QTY=xsum(x["qty"] for x in DX.values()); TOT_AMT=xsum(x["amt"] for x in DX.values())
TOT_END_AMT=xsum(CX[k]["end_amt"] for k in CX); TOT_STAG_AMT=xsum(CX[k]["stag_amt"] for k in CX)
TOT_STALE=TOT_STAG_AMT/TOT_END_AMT
CNT_XL_GRADE=Counter(x["grade"] for x in DX.values())
CNT_XL_RISK=Counter(t for x in DX.values() for t in RISK_ORDER if {"压货":"p","滞销":"q","断货":"r","数据缺失":"s"}[t] and x[{"压货":"p","滞销":"q","断货":"r","数据缺失":"s"}[t]])
RECON_CELLS=[f'{c["did"]}|{c["sid"]}' for c in CELLS if CX[(c["did"],c["sid"])]["recon"]]
STAG_SKU_CELLS=sum(CX[k]["stag"] for k in CX)
OVER_DAYS=[(did,round(DX[did]["days"],1)) for did in DEALER_IDS if DX[did]["days"]>OVERSTOCK_DAYS]
STALE_DEAL=[(did,pct6(DX[did]["stale"])) for did in DEALER_IDS if DX[did]["stale"]>STALE_SHARE]
STK_DEAL=[(did,pct6(DX[did]["stk_rate"])) for did in DEALER_IDS if DX[did]["stk_rate"]>STOCKOUT_RATE]
RECON_DEAL=[(did,DX[did]["recon"]) for did in DEALER_IDS if DX[did]["recon"]>=RECON_ANOMALY_MIN]
# 阈值边界余量断言（防Excel/Decimal口径差导致分档翻转）
margins=[]
for x in DX.values():
    margins+=[abs(x["days"]-OVERSTOCK_DAYS),abs(x["days"]-SEVERE_DAYS),abs(x["days"]-TURN_EXCELLENT),
              abs(x["stale"]-STALE_SHARE),abs(x["stale"]-SEVERE_STALE),abs(x["stale"]-STALE_EXCELLENT),
              abs(x["stk_rate"]-STOCKOUT_RATE),abs(x["stk_rate"]-SEVERE_STOCKOUT),abs(x["stk_rate"]-STOCKOUT_EXCELLENT)]
for c in CELLS: margins.append(abs(CX[(c["did"],c["sid"])]["days"]-STAGNANT_DAYS))
assert min(margins)>1e-6,min(margins)

stats_core={
 "dealers":len(DEALERS),"skus":len(SKUS),"weeks":len(WEEKS),"window_days":WINDOW_DAYS,
 "report_date":REPORT_DATE.isoformat(),"window_start":WEEK_DATES[0][0].isoformat(),"window_end":WEEK_DATES[-1][1].isoformat(),
 "dealer_sku_cells":len(CELLS),"weekly_sales_rows":1920,
 "events":{"returns":len(RET_EVENTS),"transfer_legs":len(TRF_EVENTS),"stockout_weeks":STK_N},
 "totals":{"sales_qty":TOT_QTY,"sales_amt":TOT_AMT,"begin_qty":xsum(x["begin"] for x in DX.values()),
   "end_qty":xsum(x["end"] for x in DX.values()),"avg_qty":xsum(x["avg"] for x in DX.values()),
   "end_cost_amt":TOT_END_AMT,"stag_cost_amt":TOT_STAG_AMT,"net_stale_share":TOT_STALE,
   "recon_cells":len(RECON_CELLS),"stag_sku_cells":STAG_SKU_CELLS,
   "overall_turn_days":(56.0*xsum(x["avg"] for x in DX.values()))/TOT_QTY},
 "grades":{g:CNT_XL_GRADE.get(g,0) for g in GRADE_ORDER},
 "risk_type_counts":{t:CNT_XL_RISK.get(t,0) for t in RISK_ORDER},
 "risk_instances":sum(x["trisk"] for x in DX.values()),
 "recon_cells_list":RECON_CELLS,
 "over_days_dealers":OVER_DAYS,"stale_dealers":STALE_DEAL,"stockout_dealers":STK_DEAL,"recon_dealers":RECON_DEAL,
 "per_dealer":[{"id":did,"name":d[1],"region":d[2],"level":d[3],"erp":d[4],
   "sales_qty":int(DX[did]["qty"]),"sales_amt":DX[did]["amt"],
   "begin_qty":int(DX[did]["begin"]),"end_qty":int(DX[did]["end"]),"avg_qty":DX[did]["avg"],
   "turn_days":DX[did]["days"],"turn_rate":DX[did]["turn"],
   "end_cost_amt":DX[did]["eamt"],"stag_cost_amt":DX[did]["samt"],"stale_share":DX[did]["stale"],
   "stag_skus":sum(CX[(did,s[0])]["stag"] for s in SKUS),
   "stockout_weeks":DX[did]["stk_n"],"stockout_rate":DX[did]["stk_rate"],
   "recon_skus":DX[did]["recon"],"risks":DEALER_METRICS[did]["risks"],"grade":DX[did]["grade"],
   "suggestion":"；".join(SUGGEST[t] for t in RISK_ORDER if t in DEALER_METRICS[did]["risks"]) if DEALER_METRICS[did]["risks"] else "保持现行动销与库存政策，纳入下月常规监控"} for did,d in zip(DEALER_IDS,DEALERS)],
 "thresholds":{"stagnant_days":STAGNANT_DAYS,"overstock_days":OVERSTOCK_DAYS,"severe_days":SEVERE_DAYS,
   "stale_share":STALE_SHARE,"severe_stale":SEVERE_STALE,"stockout_rate":STOCKOUT_RATE,
   "severe_stockout":SEVERE_STOCKOUT,"recon_min":RECON_ANOMALY_MIN,
   "excellent_days":TURN_EXCELLENT,"excellent_stockout":STOCKOUT_EXCELLENT,"excellent_stale":STALE_EXCELLENT,
   "sales_tol":"max(2,3%)","ship_tol":"max(2,5%)"},
 "attachments":["附件01_监控任务书与口径规则.xlsx","附件02_经销商与SKU主数据.xlsx",
   "附件03_平台周销售与出库单.xlsx","附件04_ERP库存台账.xlsx","附件05_退货串货断货事件.xlsx"],
 "deliverable":DELIVERABLE_NAME,
 "formula_semantics_max_error":formula_semantics_max_error,
}
CLOSURE_DIFFS={
 "dealer_cells":len(CELLS)-240,
 "weekly_rows":1920-1920,
 "stockout_events":STK_N-sum(d[6].get("stockout",0) for d in DEALERS),
 "returns":len(RET_EVENTS)-58,"transfer_legs":len(TRF_EVENTS)-72,
 "weekly_sales_sum":sum(sum(WEEK_SALES[k]) for k in WEEK_SALES)-TOT_QTY,
 "grade_total":sum(CNT_XL_GRADE.values())-12,
 "risk_instances":sum(x["trisk"] for x in DX.values())-len(risk_rows),
 "recon_cells":len(RECON_CELLS)-sum(x["recon"] for x in DX.values()),
 "sales_amt_diff":xl_round(amt_diff,2),
 "trf_cells_net":tr_sum_cells,"trf_events_net":tr_sum_events,
 "ret_cells":ret_sum_cells-ret_sum_events,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="经销商经营工作流是「渠道与经销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经销商招募、协议签约、进销存监控、返利核算与网络优化的全周期经营管理。"
roles="渠道经理、经销商运营专员、区域销售经理、销售运营、渠道数据分析师、经销商管理专员"
ability_options="监控经销商进销存数据 ||| 计算库存周转与呆滞指标 ||| 识别经销商经营风险 ||| 统一多源数据口径 ||| 输出经销商健康度监控报告"

prompt=f"""你是{ENTITY}渠道数据分析师。公司对全国经销商网络开展{WEEK_DATES[0][0].isoformat()}至{WEEK_DATES[-1][1].isoformat()}共8周的常规月度进销存监控，覆盖12家经销商×20个核心母婴SKU，须输出《经销商进销存月度监控报告.xlsx》，用于渠道管理层识别压货、滞销、断货与数据缺失风险并进行经销商健康度分级。

现提供：附件01监控任务书与口径规则；附件02经销商与SKU主数据（12家经销商、20个SKU的品类/速度级/成本/供货价/零售价）；附件03平台后台终端销售周明细与公司销售出库单；附件04经销商ERP库存台账（期初/入库/推算销售出库/退货/串货净额/期末）；附件05退货、串货、断货事件登记。

请完成：①将平台后台周销量、销售出库单数量、ERP库存变动三类口径统一到经销商×SKU粒度，按库存恒等式（期末=期初+入库-销量-退货+串货净额）逐格复算推算销量，并以容差规则核对动销口径差异（max(2,3%)）与出入库差异（max(2,5%)）；②计算每个经销商×SKU的期间销量、平均库存、库存周转天数（56×平均库存/期间销量）、周转率，并按SKU周转天数>180天判定呆滞；③汇总经销商级期间销量、销售额、期初/期末/平均库存、周转天数、周转率、呆滞库存占比（呆滞SKU期末成本金额/全部期末成本金额）和断货率（断货SKU周数/160）；④按阈值识别压货（周转>90天）、滞销（呆滞占比>10%）、断货（断货率>5%）、数据缺失（对账异常SKU≥2）四类风险及严重条件；⑤按互斥规则评定12家经销商健康度（风险/关注/良好/优秀）；⑥输出风险清单、统计闭合核验与经销商级建议动作。

注意：本题是全国经销商常规月度监控（12店×20SKU×8周、三类经营口径），不是年货节前专项监控（8店×15SKU、日粒度、重点经销商）。金额使用Decimal与ROUND_HALF_UP；百分比保留6位小数；周销量合计、库存恒等式、分项合计与对账计数必须闭合，所有勾稽差为0；所有结果须能由附件01~05独立复算。"""

golden=f"""《经销商进销存月度监控报告》目标结论
（{ENTITY} · 全国经销商 · {WEEK_DATES[0][0].isoformat()}至{WEEK_DATES[-1][1].isoformat()} 8周）

一、监控覆盖与总量
12家经销商×20个核心SKU×8周，期间平台终端销量合计{int(TOT_QTY):,}件、销售额{money(TOT_AMT)}元；期末库存合计{int(xsum(x['end'] for x in DX.values())):,}件、期末成本金额{money(TOT_END_AMT)}元；全网呆滞占比{pct6(TOT_STALE)}。三类口径（ERP库存台账/销售出库单/平台后台周销售）已统一至经销商×SKU粒度，对账异常SKU共{len(RECON_CELLS)}格。

二、健康度分级
12家经销商评级互斥分布：优秀{CNT_XL_GRADE.get('优秀',0)}家、良好{CNT_XL_GRADE.get('良好',0)}家、关注{CNT_XL_GRADE.get('关注',0)}家、风险{CNT_XL_GRADE.get('风险',0)}家。风险级为{ '、'.join(did for did in DEALER_IDS if DX[did]['grade']=='风险') }；良好级为{ '、'.join(did for did in DEALER_IDS if DX[did]['grade']=='良好') }。

三、四类风险分布
压货{CNT_XL_RISK.get('压货',0)}家（周转天数>90：{'、'.join(did for did,_ in OVER_DAYS)}）；滞销{CNT_XL_RISK.get('滞销',0)}家（呆滞占比>10%：{'、'.join(did for did,_ in STALE_DEAL)}，其中{'、'.join(did for did,p in STALE_DEAL if float(p.rstrip('%'))>20)}占比超20%严重线）；断货{CNT_XL_RISK.get('断货',0)}家（断货率>5%：{'、'.join(did for did,_ in STK_DEAL)}，D-09达{pct6(DX['D-09']['stk_rate'])}触及严重线）；数据缺失{CNT_XL_RISK.get('数据缺失',0)}家（对账异常SKU≥2：{'、'.join(did for did,_ in RECON_DEAL)}）。风险项合计{sum(x['trisk'] for x in DX.values())}项。

四、重点经销商结论
D-09汇婴网络（线上）：周转天数{DX['D-09']['days']:.1f}天、断货率{pct6(DX['D-09']['stk_rate'])}、对账异常{DX['D-09']['recon']}个SKU，三项风险叠加判风险，优先恢复现货并核查平台库存同步；D-12益苗经销：呆滞占比{pct6(DX['D-12']['stale'])}逼近20%严重线、断货率{pct6(DX['D-12']['stk_rate'])}、对账异常{DX['D-12']['recon']}个SKU，判风险需清退呆滞并补货；D-08康达医药连锁：周转天数{DX['D-08']['days']:.1f}天、呆滞占比{pct6(DX['D-08']['stale'])}、对账异常{DX['D-08']['recon']}个SKU，判风险；D-10信迈商贸：周转天数{DX['D-10']['days']:.1f}天压货判关注；D-11百悦母婴断货率{pct6(DX['D-11']['stk_rate'])}超2%优秀界判良好；D-01、D-02各项指标达标判优秀。

五、执行要求
交付物必须保留经销商×SKU粒度的期间销量、平均库存、周转天数、呆滞标记、期末成本金额、推算销量、动销差异、出入库差异和对账标记；对账表须覆盖全部240格并给出判定说明；健康度表须按互斥规则评级并给出建议动作；统计核验表须证明周销量合计、库存恒等式、分项合计与对账计数闭合，所有勾稽差为0。"""

steps=[
 "锁定口径：确认监控窗口（2026-09-07至2026-10-31共8周56天）、三类数据口径（ERP库存台账/销售出库单/平台后台周销售）、容差规则（动销max(2,3%)、出入库max(2,5%)）与阈值分档，区分年货节专项监控题。",
 "统一三源数据：将平台周销量1920行、ERP库存参数240格、出库单240条归并到经销商×SKU粒度，按库存恒等式逐格复算推算销量并判定动销/出入库差异。",
 "计算周转与呆滞指标：按SKU计算平均库存、周转天数（56×平均库存/期间销量）、周转率，呆滞判定（>180天或零动销有库存），汇总经销商呆滞成本占比。",
 "计算断货率与对账异常：断货率=断货SKU周数/160；对账异常=任一口径差异超容差的SKU数；核对事件计数闭合。",
 "识别四类风险并评级：压货>90天、滞销>10%、断货>5%、数据缺失≥2个SKU；按严重条件与互斥规则评定12家经销商健康度。",
 "输出报告与核验：汇总监控总览、风险清单（经销商×风险类型）、经销商建议动作，统计核验表证明所有勾稽差为0。",
]

rubrics=[
 ["三源口径统一与对账闭合","须将平台周销量、销售出库单、ERP库存台账统一到经销商×SKU粒度（240格），按库存恒等式逐格复算推算销量；动销容差max(2,3%)、出入库容差max(2,5%)；对账异常SKU共"+str(len(RECON_CELLS))+"格，健康度表对账异常数合计与明细对账标记数一致","多源进销存监控的核心是口径统一而非简单加总；容差规则决定哪些差异构成数据缺失证据","附件01口径规则、附件03/04/05、交付物三源口径对账/经销商×SKU明细/统计与核验","240格全覆盖；对账异常="+str(len(RECON_CELLS))+"格；计数闭合差0；容差±0件","允许调整列顺序或拆分工作表，但每格必须可追溯到平台周销量、期初/入库/期末/退货/串货与出库数量","只用单一口径（如仅平台销量）下结论、漏掉出库-入库在途差异或不设容差直接判异常——口径统一失败"],
 ["库存周转天数与周转率计算正确","周转天数=56×平均库存/期间销量，平均库存=Σ(期初+期末)/2按SKU加总；周转率=期间销量/平均库存；12家经销商周转天数范围"+str(min(round(x['days'],1) for x in DX.values()))+"~"+str(max(round(x['days'],1) for x in DX.values()))+"天","周转指标是压货/滞销判定的分母基础，窗口天数必须用56天而非30/90","附件02主数据、附件04库存台账、交付物经销商×SKU明细/经销商健康度","周转天数=56×平均库存/销量；金额/天数容差±0.01；比率6位小数","允许用等价公式（如平均库存×56/销量）展示，但窗口必须为56天且分子分母同店同SKU口径","用30天或90天窗口、把期初期末简单相加不除2、或跨店汇总后再算天数——周转计算失败"],
 ["呆滞判定与占比计算正确","SKU粒度呆滞=周转天数>180天或期间销量=0且期末>0；经销商呆滞占比=呆滞SKU期末成本金额/全部期末成本金额；全网呆滞占比"+pct6(TOT_STALE)+"，呆滞SKU格数"+str(STAG_SKU_CELLS)+"格","呆滞必须先在SKU粒度判定再按成本金额汇总，不能用经销商整体周转天数替代","附件02成本单价、附件04期末库存、交付物经销商×SKU明细/经销商健康度/监控总览","呆滞占比6位小数；成本金额2位小数；SKU格数="+str(STAG_SKU_CELLS)+"，容差±0","允许调整呆滞阈值展示顺序，但180天界、成本金额口径与SKU粒度判定不得改变","按销量件数而非成本金额算占比、漏判零动销SKU、或把呆滞判定放在经销商粒度——呆滞计算失败"],
 ["断货率与断货周识别正确","断货率=断货SKU周数/(20SKU×8周=160)；断货周=平台周销售标记为断货的SKU·周；12家断货率范围"+pct6(min(x['stk_rate'] for x in DX.values()))+"~"+pct6(max(x['stk_rate'] for x in DX.values()))+"，断货周总数"+str(STK_N)+"周","断货率分母固定160，断货周须与平台周销售明细标记一致","附件03周销售断货标记、附件05断货登记、交付物经销商健康度/统计与核验","断货率=计数/160；断货周总数="+str(STK_N)+"；容差±0周","允许把损失销量作为参考列示，但断货率必须按登记周数/160计算","把损失销量当断货率分子、分母误用销售周数或把断货周销量计入期间销量——断货计算失败"],
 ["四类风险识别完整且阈值正确","须识别压货（周转>90天）、滞销（呆滞占比>10%）、断货（断货率>5%）、数据缺失（对账异常SKU≥2）四类；风险项合计"+str(sum(x['trisk'] for x in DX.values()))+"项；风险级经销商为"+"、".join(did for did in DEALER_IDS if DX[did]['grade']=='风险')+"（D-08/D-09/D-12）","风险阈值直接决定评级，严重条件（风险项≥3或断货>10%或呆滞>20%或周转>120天）须单独判定","附件01阈值表、附件03-05、交付物风险清单/经销商健康度","风险项="+str(sum(x['trisk'] for x in DX.values()))+"项；风险级3家；各类计数"+str({t:CNT_XL_RISK.get(t,0) for t in RISK_ORDER}).replace("'","")+"，容差±0","允许合并展示风险明细，但四类风险、阈值与严重条件缺一不可","漏掉数据缺失风险（只看库存不看口径差异）、阈值用错（如断货>10%才算风险）、或把严重条件与一般风险混为一谈——风险识别失败"],
 ["健康度评级互斥分档正确","评级规则：风险=风险项≥3或断货率>10%或呆滞占比>20%或周转天数>120；关注=有风险项未达严重；优秀=周转≤45天且断货率≤2%且呆滞占比≤5%；其余=良好；分布为优秀"+str(CNT_XL_GRADE.get('优秀',0))+"/良好"+str(CNT_XL_GRADE.get('良好',0))+"/关注"+str(CNT_XL_GRADE.get('关注',0))+"/风险"+str(CNT_XL_GRADE.get('风险',0))+"，合计12","评级是报告核心交付，互斥分档顺序决定边界案例归属","附件01分档标准、交付物经销商健康度/监控总览/风险清单","评级分布4/1/6/3（优秀/良好/关注/风险）；评级与风险项数、严重条件逐一对应，容差±0","允许增加评级说明列，但不得改变互斥优先级（风险>关注>优秀>良好）","评级与指标矛盾（如D-09断货率11.25%仍评关注）、分档重叠或合计不等于12——评级失败"],
 ["数据缺失根因定位到SKU","须定位具体异常SKU及差异方向（动销口径差异或出入库差异），异常清单"+str(len(RECON_CELLS))+"格；例：D-04/D-06/D-08/D-09/D-12为对账异常高发经销商","数据缺失风险的价值在于可执行的排查清单，而非仅计数","附件04核对状态、附件05事件、交付物三源口径对账/经销商×SKU明细","异常SKU="+str(len(RECON_CELLS))+"格；按经销商分布"+str({did:DX[did]['recon'] for did in DEALER_IDS if DX[did]['recon']}).replace("'","")+"，容差±0","允许只列动销差异或出入库差异之一，但两类证据均须可追溯","只写“存在数据缺失”不给SKU清单，或把容差内正常在途误判为异常——根因定位失败"],
 ["统计闭合、舍入与精度正确","周销量合计=期间销量合计；库存恒等式逐格成立；分项合计=合计；对账计数闭合；金额Decimal+ROUND_HALF_UP两位、百分比6位小数","月度监控报告需审计级复算，任何勾稽差非零即证据链断裂","交付物统计与核验/监控总览、stats.json","全部勾稽差=0（销售额汇总顺序不同允许±0.01舍入）；百分比格式0.000000%；金额容差±0.01","允许列顺序与展示形式不同，但闭合关系与精度不得降低","用银行家舍入、百分比保留2位、勾稽差非零、计数对不上——统计失败"],
 ["报告结构与证据链完整","交付物应含监控总览、经销商×SKU明细、经销商健康度、三源口径对账、风险清单、口径与阈值、统计与核验等工作表；关键数字可由底稿公式独立复算","经销商健康度报告是决策依据，必须有底稿支撑而非结论先行","附件01-05、交付物全部工作表","工作表齐全；240格明细、1920行周销量底稿、12行健康度、风险清单"+str(len(risk_rows))+"行","允许调整工作表命名与排版，但底稿数据、公式链与核验表缺一不可","只有结论页没有明细底稿、公式缺失无法复算、或证据链断裂——结构失败"],
 ["经销商级建议动作与洞察（加分项）","针对风险/关注经销商给出可执行建议并引用实算指标，如D-09断货率"+pct6(DX['D-09']['stk_rate'])+"需优先补货、D-12呆滞占比"+pct6(DX['D-12']['stale'])+"逼近20%严重线需清退、D-08周转"+str(round(DX['D-08']['days'],1))+"天需消化库存","加分项考察把监控结果转化为渠道经营动作的能力","交付物经销商健康度建议动作列、风险清单、监控总览","建议须引用具体经销商、指标数值与阈值对比；至少覆盖全部风险级经销商","允许不同建议措辞，但必须基于本期实算结果且与风险类型对应","只写“加强管理”“持续关注”等空泛建议，或建议与风险类型不匹配——不构成加分"],
]

spec={
 "tid":TID,"s2":S2,"s3":S3,"industry":INDUSTRY,"meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴行业渠道运营与销售数据分析经验，主导过全国经销商网络月度进销存监控、ERP/出库单/平台三口径对账、库存周转与呆滞指标体系建设、经销商健康度分级与风险预警；熟悉用友/金蝶/管家婆/秦丝/聚水潭等经销商ERP数据、Decimal级金额勾稽、百分比6位精度与审计级统计闭合验证。",
 "prompt":prompt,
 "attach_list":"附件01_监控任务书与口径规则.xlsx；附件02_经销商与SKU主数据.xlsx；附件03_平台周销售与出库单.xlsx；附件04_ERP库存台账.xlsx；附件05_退货串货断货事件.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为经销商进销存监控不是单表加总。附件01固化监控窗口、三类口径、库存恒等式、容差与阈值分档规则；附件02提供12家经销商主数据（区域/等级/ERP/规模系数）与20个SKU主数据（品类/速度级/成本/供货价/零售价）；附件03提供平台后台周销售明细1920行与销售出库单240条（公司发货口径）；附件04提供ERP库存台账240格（期初/入库/推算销售出库/退货/串货净额/期末）；附件05提供退货58条、串货72条腿、断货登记54条事件。缺任一附件，三口径统一、周转呆滞指标、断货率或风险识别均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"经销商进销存月度监控报告.xlsx（deliverables/，9个工作表：监控总览/经销商×SKU明细/三源口径对账/经销商健康度/风险清单/口径与阈值/统计与核验/监控说明/周销售底稿，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览汇总关键指标、健康度分布与风险类型分布；经销商×SKU明细保留240格的期间销量、平均库存、周转天数、呆滞标记、期末成本金额、推算销量、动销/出入库差异与对账标记；三源口径对账逐格给出判定说明；健康度表按互斥规则评级并附建议动作；风险清单按经销商×风险类型列示当前值、阈值与责任岗位；口径与阈值表固化全部参数；统计与核验表证明周销量合计、库存恒等式、分项合计与对账计数闭合；监控说明与周销售底稿保存公式唯一数据源快照。该底稿是渠道管理层月度经营决策与经销商分级依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")
task_md=f'''---
title: 监控经销商进销存 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控经销商进销存 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby对全国12家经销商开展{WEEK_DATES[0][0].isoformat()}至{WEEK_DATES[-1][1].isoformat()}共8周常规月度进销存监控，覆盖20个核心母婴SKU。任务链路为三类口径统一（平台周销售/销售出库单/ERP库存）→周转天数与呆滞指标→断货率与对账异常→压货/滞销/断货/数据缺失风险识别→经销商健康度分级→月度监控报告。

## 与同波其他题区隔

- 本题是**全国经销商常规月度监控**：12家经销商×20 SKU×8周，三类经营口径统一。
- T2 `7709037473922780991` 是年货节前重点经销商专项监控：8家重点经销商×15个年货节SKU、日粒度、聚焦节前压货与效期风险，与本题粒度、SKU范围与监控目的均不同。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 覆盖：{len(DEALERS)}家经销商×{len(SKUS)}个SKU×{len(WEEKS)}周，{len(CELLS)}个经销商×SKU格，周销售{1920}行。
- 总量：期间销量{int(TOT_QTY):,}件、销售额{money(TOT_AMT)}元；期末成本金额{money(TOT_END_AMT)}元；全网呆滞占比{pct6(TOT_STALE)}。
- 评级：优秀{CNT_XL_GRADE.get('优秀',0)}/良好{CNT_XL_GRADE.get('良好',0)}/关注{CNT_XL_GRADE.get('关注',0)}/风险{CNT_XL_GRADE.get('风险',0)}，合计12。
- 风险：压货{CNT_XL_RISK.get('压货',0)}/滞销{CNT_XL_RISK.get('滞销',0)}/断货{CNT_XL_RISK.get('断货',0)}/数据缺失{CNT_XL_RISK.get('数据缺失',0)}，风险项合计{sum(x['trisk'] for x in DX.values())}。
- 对账：异常SKU {len(RECON_CELLS)}格；断货周{STK_N}周；退货{len(RET_EVENTS)}条、串货{len(TRF_EVENTS)}条腿。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_监控任务书与口径规则.xlsx、附件02_经销商与SKU主数据.xlsx、附件03_平台周销售与出库单.xlsx、附件04_ERP库存台账.xlsx、附件05_退货串货断货事件.xlsx
- `deliverables/`（1）：经销商进销存月度监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 监控经销商进销存 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控经销商进销存

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 棉朵BloomBaby全国经销商月度进销存监控：三口径统一、周转呆滞指标、四类风险、健康度分级 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：监控经销商进销存数据、计算库存周转与呆滞指标、识别经销商经营风险、统一多源数据口径、输出经销商健康度监控报告。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 市场与对象：全国{len(DEALERS)}家经销商×{len(SKUS)}个核心母婴SKU×{len(WEEKS)}周（{WEEK_DATES[0][0].isoformat()}至{WEEK_DATES[-1][1].isoformat()}，56天）。
- 三类口径：平台后台周销售（终端动销）、销售出库单（公司发货）、ERP库存台账（期初/入库/推算销售/退货/串货净额/期末）。
- 恒等式：期末=期初+入库-期间销量-退货+串货净额；推算销量=期初+入库-期末-退货+串货。
- 容差：动销口径差异max(2,3%)，出入库差异max(2,5%)；对账异常SKU≥2判数据缺失。
- 指标：周转天数=56×平均库存/期间销量；呆滞=SKU周转>180天；断货率=断货SKU周数/160。
- 风险阈值：压货>90天、滞销>10%、断货>5%；严重线120天/20%/10%或风险项≥3。
- 评级：风险/关注/良好/优秀互斥分档。

## 与同波题目的实质区隔

本题是全国经销商**常规月度监控**（12店×20SKU×8周、三类经营口径、月度健康度报告）。T2 `7709037473922780991` 是年货节前**专项监控**（8家重点经销商×15个年货节SKU、日粒度、节前压货/动销/效期/区域断货），两题在经销商范围、SKU范围、时间粒度、监控目的与口径体系上均不同。

## 关键数字（stats.json实算）

- 总量：销量{int(TOT_QTY):,}件、销售额{money(TOT_AMT)}元、期末成本金额{money(TOT_END_AMT)}元、全网呆滞占比{pct6(TOT_STALE)}。
- 评级：优秀{CNT_XL_GRADE.get('优秀',0)}/良好{CNT_XL_GRADE.get('良好',0)}/关注{CNT_XL_GRADE.get('关注',0)}/风险{CNT_XL_GRADE.get('风险',0)}。
- 风险：压货{CNT_XL_RISK.get('压货',0)}/滞销{CNT_XL_RISK.get('滞销',0)}/断货{CNT_XL_RISK.get('断货',0)}/数据缺失{CNT_XL_RISK.get('数据缺失',0)}，合计{sum(x['trisk'] for x in DX.values())}项。
- 对账：异常{len(RECON_CELLS)}格；断货{STK_N}周；退货{len(RET_EVENTS)}条、串货{len(TRF_EVENTS)}条腿。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_监控任务书与口径规则.xlsx、附件02_经销商与SKU主数据.xlsx、附件03_平台周销售与出库单.xlsx、附件04_ERP库存台账.xlsx、附件05_退货串货断货事件.xlsx
- deliverables/：经销商进销存月度监控报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"entity":ENTITY,"company":COMPANY,
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "sales_amt_unrounded_diff":amt_diff,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
post_stats_hits=scan_forbidden()
assert not post_stats_hits,post_stats_hits
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"semantic_error":formula_semantics_max_error,
 "grades":dict(CNT_XL_GRADE),"risks":dict(CNT_XL_RISK),"recon":len(RECON_CELLS),"stats":"tmp/stats.json"},ensure_ascii=False))
