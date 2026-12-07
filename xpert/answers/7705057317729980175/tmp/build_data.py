# -*- coding: utf-8 -*-
"""题 7705057317729980175 · 经营损益分析工作流/核验经营收入数据
场景：2025年10月经营收入三方核验——ERP订单台账 vs 平台结算报表 vs 退款拒付明细。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json（含真值与桥接分解）
"""
import json, os, sys
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave90_common as w
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057317729980175"
OUT = f"{BASE}/attachments"; DEL = f"{BASE}/deliverables"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC"); NEG = Font(color="C00000")

D0, D1 = date(2025, 9, 1), date(2025, 10, 31)
DATES = [(D0 + timedelta(days=i)) for i in range((D1 - D0).days + 1)]

# ---------------- 站点 ----------------
# ccy, 平台费率, 日均GMV基数(原币), 退款率, 平均客单价(原币)
SITES = {
    "Amazon US":       {"ccy": "USD", "fee": 0.15, "daily": 10800, "refund": 0.045, "aov": 62},
    "Amazon DE":       {"ccy": "EUR", "fee": 0.15, "daily": 5400,  "refund": 0.048, "aov": 68},
    "Amazon UK":       {"ccy": "GBP", "fee": 0.15, "daily": 4100,  "refund": 0.048, "aov": 71},
    "TikTok Shop US":  {"ccy": "USD", "fee": 0.08, "daily": 2300,  "refund": 0.060, "aov": 38},
    "MercadoLibre MX": {"ccy": "MXN", "fee": 0.14, "daily": 22000, "refund": 0.055, "aov": 690},
    "Shopify US":      {"ccy": "USD", "fee": 0.03, "daily": 3300,  "refund": 0.035, "aov": 84},
}
SITE_ORDER = ["Amazon US", "Amazon DE", "Amazon UK", "TikTok Shop US", "MercadoLibre MX", "Shopify US"]

# ---------------- 汇率 ----------------
# 月均汇率（台账折算用）：1外币=USD；结算日汇率（批次用）
FX_AVG = {
    "USD": {"2025-08": 1.0, "2025-09": 1.0, "2025-10": 1.0},
    "EUR": {"2025-08": 1.0900, "2025-09": 1.0810, "2025-10": 1.0780},
    "GBP": {"2025-08": 1.3180, "2025-09": 1.3010, "2025-10": 1.2980},
    "MXN": {"2025-08": 0.0575, "2025-09": 0.0568, "2025-10": 0.0565},
}
FX_SETTLE = {  # 结算日实际汇率（批次结算日）
    "2025-10-03": {"USD": 1.0, "EUR": 1.0880, "GBP": 1.3050, "MXN": 0.0570},
    "2025-10-08": {"USD": 1.0, "EUR": 1.0850, "GBP": 1.3020, "MXN": 0.0568},
    "2025-10-14": {"USD": 1.0, "EUR": 1.0815, "GBP": 1.2985, "MXN": 0.0566},
    "2025-10-18": {"USD": 1.0, "EUR": 1.0790, "GBP": 1.2960, "MXN": 0.0564},
    "2025-10-22": {"USD": 1.0, "EUR": 1.0770, "GBP": 1.2940, "MXN": 0.0563},
    "2025-10-25": {"USD": 1.0, "EUR": 1.0755, "GBP": 1.2925, "MXN": 0.0562},
    "2025-10-29": {"USD": 1.0, "EUR": 1.0730, "GBP": 1.2900, "MXN": 0.0560},
    "2025-10-31": {"USD": 1.0, "EUR": 1.0720, "GBP": 1.2890, "MXN": 0.0559},
}

def fx_avg(ccy, month): return FX_AVG[ccy][month]
def fx_settle(ccy, dstr): return FX_SETTLE[dstr][ccy]

# ---------------- 日粒度订单数据 ----------------
def dow_factor(dt):
    # 周末略高；10月上旬国庆+双11预热抬升；9月基准
    dow = dt.weekday()  # Mon=0
    f = [0.95, 0.95, 1.00, 1.05, 1.10, 1.18, 1.15][dow]
    if dt.month == 10 and dt.day <= 7: f *= 1.15   # 国庆
    elif dt.month == 10 and dt.day <= 15: f *= 1.06  # 双11预热
    elif dt.month == 9: f *= 0.97
    return f

ledger = {}   # (site, date) -> dict
for site in SITE_ORDER:
    cfg = SITES[site]; ccy = cfg["ccy"]
    for dt in DATES:
        gmv = round(cfg["daily"] * dow_factor(dt) * (1 + 0.03 * ((dt.toordinal() % 7) - 3) / 3), 2)
        refund = round(gmv * cfg["refund"], 2)
        orders = max(1, round(gmv / cfg["aov"]))
        ledger[(site, dt)] = {"gmv": gmv, "refund": refund, "orders": orders}

def win_sum(site, d1, d2, field):
    return round(sum(v[field] for (s, dt), v in ledger.items()
                     if s == site and d1 <= dt <= d2), 2)

# ---------------- 结算日历（权威定义，写入规则附件） ----------------
# 每批: (batch_id, site, 覆盖起, 覆盖止, 结算日)
BATCHES_TRUE = [
    # Amazon 系：半月结 T+14
    ("AMZ-US-092916", "Amazon US",       date(2025,9,16), date(2025,9,30), date(2025,10,14)),
    ("AMZ-US-100115", "Amazon US",       date(2025,10,1),  date(2025,10,15), date(2025,10,29)),
    ("AMZ-DE-092916", "Amazon DE",       date(2025,9,16), date(2025,9,30), date(2025,10,14)),
    ("AMZ-DE-100115", "Amazon DE",       date(2025,10,1),  date(2025,10,15), date(2025,10,29)),
    ("AMZ-UK-092916", "Amazon UK",       date(2025,9,16), date(2025,9,30), date(2025,10,14)),
    ("AMZ-UK-100115", "Amazon UK",       date(2025,10,1),  date(2025,10,15), date(2025,10,29)),
    # TikTok：周结 T+7（10/16-24批次将缺失=E2）
    ("TT-US-092916",  "TikTok Shop US",  date(2025,9,16), date(2025,9,30), date(2025,10,8)),
    ("TT-US-100115",  "TikTok Shop US",  date(2025,10,1),  date(2025,10,15), date(2025,10,22)),
    ("TT-US-101624",  "TikTok Shop US",  date(2025,10,16), date(2025,10,24), date(2025,10,31)),
    # Shopify：近实时 T+3
    ("SH-US-092916",  "Shopify US",      date(2025,9,16), date(2025,9,30), date(2025,10,3)),
    ("SH-US-100115",  "Shopify US",      date(2025,10,1),  date(2025,10,15), date(2025,10,18)),
    ("SH-US-101628",  "Shopify US",      date(2025,10,16), date(2025,10,28), date(2025,10,31)),
    # MercadoLibre：月结 T+30（覆盖上月整月）
    ("MX-0921",       "MercadoLibre MX", date(2025,9,1),  date(2025,9,30), date(2025,10,25)),
]

def batch_amounts(site, d1, d2):
    """覆盖窗口内销售额/退款额（原币），按台账日数据加总"""
    return win_sum(site, d1, d2, "gmv"), win_sum(site, d1, d2, "refund")

# ---------------- 生成结算报表（含植入错误） ----------------
# 错误定义:
#  E1 AMZ-US-100115 覆盖销售额虚增4%
#  E2 TT-US-101624 整批漏记（不写入报表）
#  E3 SH-US-101628 批次重复出现两次
#  E4 MX-0921 结算汇率错录 0.0585（正确0.0562）
#  E5 AMZ-DE-092916 覆盖期间错写为9/16-10/02且金额按错窗口加总（与下一批10/1-15重叠）
settle_rows = []   # 报表行（含错）
truth = {}         # batch_id -> 真值
for bid, site, d1, d2, sd in BATCHES_TRUE:
    ccy = SITES[site]["ccy"]
    sales, ref = batch_amounts(site, d1, d2)
    rep_d1, rep_d2 = d1, d2
    rep_sales, rep_ref = sales, ref
    rep_fx = fx_settle(ccy, sd.isoformat())
    err = ""
    if bid == "AMZ-US-100115":
        rep_sales = round(sales * 1.04, 2); err = "E1"
    if bid == "TT-US-101624":
        continue  # E2 整批不写入
    if bid == "MX-0921":
        rep_fx = 0.0585; err = "E4"
    if bid == "AMZ-DE-092916":
        rep_d2 = date(2025,10,2)
        rep_sales, rep_ref = batch_amounts(site, d1, rep_d2); err = "E5"
    fee = round((rep_sales - rep_ref) * SITES[site]["fee"], 2)
    net_local = round(rep_sales - rep_ref - fee, 2)
    confirm_usd = round((rep_sales - rep_ref) * rep_fx, 2)
    net_usd = round(net_local * rep_fx, 2)
    truth[bid] = {"site": site, "d1": d1.isoformat(), "d2": d2.isoformat(), "sd": sd.isoformat(),
                  "sales": sales, "refund": ref, "fx": rep_fx if err != "E4" else fx_settle(ccy, sd.isoformat()),
                  "fee": round((sales - ref) * SITES[site]["fee"], 2)}
    settle_rows.append({"bid": bid, "site": site, "ccy": ccy, "d1": rep_d1.isoformat(),
                        "d2": rep_d2.isoformat(), "sd": sd.isoformat(),
                        "sales": rep_sales, "refund": rep_ref, "fee": fee,
                        "fx": rep_fx, "confirm_usd": confirm_usd, "net_usd": net_usd,
                        "err": err})
# E3: Shopify 10/16-28 批次重复
sh_dup = [r for r in settle_rows if r["bid"] == "SH-US-101628"]
if sh_dup:
    settle_rows.append(dict(sh_dup[0]))
settle_rows.sort(key=lambda r: (r["sd"], r["site"]))

# ---------------- 台账10月/9月汇总（真值） ----------------
def ledger_month(site, month):
    g = sum(v["gmv"] for (s, dt), v in ledger.items() if s == site and dt.month == int(month[-2:]))
    r = sum(v["refund"] for (s, dt), v in ledger.items() if s == site and dt.month == int(month[-2:]))
    return round(g, 2), round(r, 2)

OCT = "2025-10"; SEP = "2025-09"
ledger_oct = {}   # site -> {gmv, refund, net_local, net_usd}
for site in SITE_ORDER:
    ccy = SITES[site]["ccy"]
    g, r = ledger_month(site, OCT)
    net_local = round(g - r, 2)
    ledger_oct[site] = {"gmv": g, "refund": r, "net_local": net_local,
                        "net_usd": round(net_local * fx_avg(ccy, OCT), 2)}

# ---------------- 桥接分解（真值口径） ----------------
# 对每站： Oct结算批次 = sd在10月的批次； 覆盖窗口属Sep部分=上期结转； Oct未覆盖日=在途
bridge = {}
for site in SITE_ORDER:
    ccy = SITES[site]["ccy"]
    oct_batches = [r for r in settle_rows if r["site"] == site and r["sd"].startswith("2025-10")]
    # 注意：E2缺失批次不在报表——真值侧仍要算"应有"批次；桥接按真值计算
    true_batches = [b for b in BATCHES_TRUE if b[1] == site]
    oct_true = [b for b in true_batches if b[4].month == 10]
    # 上期结转：覆盖窗口在9月的批次净额×sep均价
    prior = 0.0; fx_diff = 0.0; covered_oct_net_local = 0.0
    for bid, s_, d1, d2, sd in true_batches:
        if sd.month != 10: continue
        sales, ref = batch_amounts(s_, d1, d2)
        net_local = round(sales - ref, 2)
        month = "2025-09" if d2.month == 9 else "2025-10"
        bfx = fx_settle(ccy, sd.isoformat())
        if d2.month == 9:
            prior += net_local * fx_avg(ccy, "2025-09")
        else:
            covered_oct_net_local += net_local
        fx_diff += net_local * (bfx - fx_avg(ccy, month))
    # 在途：10月内未被任何10月批次覆盖的日期净销售
    covered_dates = set()
    for bid, s_, d1, d2, sd in true_batches:
        if sd.month != 10: continue
        d = d1
        while d <= d2:
            if d.month == 10: covered_dates.add(d)
            d += timedelta(days=1)
    transit_local = 0.0
    for dt in DATES:
        if dt.month == 10 and dt not in covered_dates:
            transit_local += ledger[(site, dt)]["gmv"] - ledger[(site, dt)]["refund"]
    transit_local = round(transit_local, 2)
    transit_usd = round(transit_local * fx_avg(ccy, OCT), 2)
    bridge[site] = {"prior_usd": round(prior, 2), "transit_usd": transit_usd,
                    "fx_diff_usd": round(fx_diff, 2),
                    "covered_oct_local": covered_oct_net_local,
                    "ledger_oct_usd": ledger_oct[site]["net_usd"],
                    "ccy": ccy}

# ---------------- 退款与拒付明细（10月，site×date×type） ----------------
refund_rows = []
for site in SITE_ORDER:
    ccy = SITES[site]["ccy"]
    for dt in DATES:
        if dt.month != 10: continue
        v = ledger[(site, dt)]
        total_ref = v["refund"]
        charge = round(total_ref * 0.08, 2)          # 拒付占8%
        ret_ref = round(total_ref - charge, 2)       # 退货退款
        cnt_ret = max(1, round(ret_ref / (SITES[site]["aov"] * 0.5)))
        cnt_chg = 1 if charge > 0 else 0
        # 结算状态：退款日是否落在该站10月已结算批次覆盖窗口
        covered = False
        for bid, s_, d1, d2, sd in BATCHES_TRUE:
            if s_ == site and sd.month == 10 and d1 <= dt <= d2:
                covered = True
        status = "已结算" if covered else "待结算"
        refund_rows.append({"site": site, "ccy": ccy, "date": dt.isoformat(),
                            "type": "退货退款", "amount": ret_ref, "cnt": cnt_ret, "status": status})
        if cnt_chg:
            refund_rows.append({"site": site, "ccy": ccy, "date": dt.isoformat(),
                                "type": "拒付chargeback", "amount": charge, "cnt": cnt_chg, "status": status})
# E6: Amazon UK 2025-10-20 追加一条拒付记录（附件03虚增，不在台账退款内）
refund_rows.append({"site": "Amazon UK", "ccy": "GBP", "date": "2025-10-20",
                    "type": "拒付chargeback", "amount": 42.50, "cnt": 1, "status": "已结算"})
# 校验：E6使UK 10-20退款合计 > 台账退款列

# ---------------- 附件01 台账 ----------------
wb = Workbook(); ws = wb.active; ws.title = "订单收入台账"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验项目 · 附件01 ERP订单收入台账（2025-09-01~10-31，按日×站点）"])
ws.append(["站点", "币种", "日期", "订单数", "GMV(原币)", "退款金额(原币)", "净销售(原币)"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for site in SITE_ORDER:
    ccy = SITES[site]["ccy"]
    for dt in DATES:
        v = ledger[(site, dt)]
        ws.append([site, ccy, dt.isoformat(), v["orders"], v["gmv"], v["refund"],
                   round(v["gmv"] - v["refund"], 2)])
ws.append([])
ws.append(["口径说明",
 "1) GMV=当日订单成交金额（未扣退款）；退款金额=当日处理的退款与拒付（含历史订单退货）；净销售=GMV-退款。",
 "2) 金额为站点当地币种（币种列）；USD折算须用附件05当月平均汇率（权责发生制口径，按订单/退款发生日归属月份）。",
 "3) 该表覆盖2025-09-01~10-31，为核验10月结算批次（部分覆盖9月订单）与10月台账收入所必需。",
 "4) 平台费/履约费不在本表，见附件02结算报表。"])
wb.save(f"{OUT}/附件01_订单收入台账.xlsx")

# ---------------- 附件02 结算报表 ----------------
wb = Workbook(); ws = wb.active; ws.title = "结算报表"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验项目 · 附件02 平台结算报表（2025-10月到账批次）"])
ws.append(["结算批次号", "站点", "币种", "覆盖期间起", "覆盖期间止", "结算日期",
           "覆盖销售额(原币)", "覆盖退款(原币)", "平台费(原币)", "结算汇率",
           "销售确认USD", "净结算USD"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for r in settle_rows:
    ws.append([r["bid"], r["site"], r["ccy"], r["d1"], r["d2"], r["sd"],
               r["sales"], r["refund"], r["fee"], r["fx"], r["confirm_usd"], r["net_usd"]])
ws.append([])
ws.append(["口径说明",
 "1) 覆盖期间=该批次对应平台订单的发货/完成期间；结算日期=平台实际回款日。",
 "2) 覆盖销售额/覆盖退款为该期间内平台口径销售与退款（原币）；销售确认USD=（覆盖销售额-覆盖退款）×结算汇率；平台费=（覆盖销售额-覆盖退款）×平台费率；净结算USD=销售确认USD-平台费USD。",
 "3) 结算汇率为平台回款结算日实际折算汇率，见附件05结算日汇率表。",
 "4) 本表仅含2025-10月到账批次；各站结算周期见附件04规则。"])
wb.save(f"{OUT}/附件02_平台结算报表.xlsx")

# ---------------- 附件03 退款与拒付明细 ----------------
wb = Workbook(); ws = wb.active; ws.title = "退款拒付明细"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验项目 · 附件03 退款与拒付明细（2025-10月）"])
ws.append(["站点", "币种", "日期", "类型", "退款笔数", "金额(原币)", "结算状态"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for r in refund_rows:
    ws.append([r["site"], r["ccy"], r["date"], r["type"], r["cnt"], r["amount"], r["status"]])
ws.append([])
ws.append(["口径说明",
 "1) 退货退款=买家退货退款；拒付chargeback=信用卡拒付扣款，金额已从平台回款中扣除。",
 "2) 结算状态=该退款是否已包含在某个已到账结算批次的覆盖退款内（判定规则见附件04 RV-08）；待结算退款将在后续批次扣减。",
 "3) 本表金额为站点当地币种；与附件01台账退款金额列按站点×日勾稽（附件03为类型拆分视图，合计应等于台账退款列）。",
 "4) 9月退款不在本表（已在9月报表核验），但9月16-30日退款会随10月批次结算。"])
wb.save(f"{OUT}/附件03_退款与拒付明细.xlsx")

# ---------------- 附件04 规则 ----------------
wb = Workbook(); ws = wb.active; ws.title = "核验规则"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验项目 · 附件04 收入确认与核验规则（RV-01~RV-12）"])
ws.append(["规则编号", "规则名称", "口径内容"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
rules = [
 ("RV-01","双口径定义","台账口径（权责发生制）：收入按订单/退款发生日确认，GMV-退款=净销售，按发生月平均汇率折USD（附件05）。结算口径（现金制）：收入按平台回款批次确认，(覆盖销售额-覆盖退款)×结算汇率折USD（附件02）。两口径差异须分解说明，不得混用。"),
 ("RV-02","台账权威性","附件01为订单收入唯一权威源：GMV/退款/净销售按站点×日记录，覆盖2025-09-01~10-31。核验覆盖销售额时，以台账日数据按覆盖期间加总为基准复算。"),
 ("RV-03","结算报表权威字段","附件02各批次的权威字段为：结算批次号/站点/覆盖期间起止/结算日期/结算汇率。覆盖销售额、覆盖退款、平台费、销售确认USD、净结算USD均为报表值，须与台账复算值比对。"),
 ("RV-04","汇率口径","台账折算用当月平均汇率（附件05月均列）；结算折算用批次结算日汇率（附件05结算日列）。FX差异=覆盖净销售额原币×（结算汇率-覆盖期所属月平均汇率），覆盖期间跨月时按月拆分计算。"),
 ("RV-05","差异分类树","台账与结算差异分解为四类：①时间性差异=在途（10月内未被任何10月批次覆盖的净销售）与上期结转（10月批次覆盖的9月净销售）；②汇率差异=各批次覆盖净销售×（结算汇率-月均汇率）；③退款跨期=含在①②内的退款时点差（不单列金额，归入时间性）；④数据错误=覆盖额错报/批次重复/批次漏记/汇率录错/覆盖边界错误。"),
 ("RV-06","容差与定位","单站点|核验差异|>0.5%或>300USD须定位到具体批次根因；汇总层面差异必须全部分解到分类，不允许轧差。"),
 ("RV-07","平台费边界","平台费为成本项不参与收入核验：销售确认USD=(覆盖销售额-覆盖退款)×结算汇率；净结算USD=销售确认USD-平台费USD。核验对象为销售确认口径。"),
 ("RV-08","退款口径","台账退款按退款处理日扣减当月收入；结算退款按平台批次覆盖期扣减。退款结算状态判定：退款日落在该站某10月到账批次覆盖期间内→已结算，否则→待结算。拒付chargeback同口径。"),
 ("RV-09","处理等级","P0=影响已确认收入>1%或>5,000USD；P1=0.3%~1%；P2=其余。数据错误按影响金额定级。"),
 ("RV-10","交付要求","输出《2025年10月经营收入核验报告》：分站点桥接表（台账收入→上期结转→在途→汇率差→数据错误更正→核验后结算口径收入）、差异分类明细、数据错误清单、退款勾稽、核验结论与调整建议。"),
 ("RV-11","在途定义","在途=2025-10-01~10-31内未被任何2025-10月到账批次覆盖期间覆盖的净销售额（GMV-退款），按10月平均汇率折USD。各站结算周期：Amazon US/DE/UK半月结T+14（覆盖1-15/16-月末）；TikTok Shop US周结T+7（覆盖1-15/16-24/25-月末）；Shopify US近实时T+3（覆盖至结算日前第3日）；MercadoLibre MX月结T+30（覆盖上月整月）。"),
 ("RV-12","勾稽要求","核验后结算口径收入=台账10月净收入+上期结算流入-在途-汇率差±数据错误更正；各桥接项须可由附件01/02/05独立复算，勾稽残差为0。"),
]
for r in rules: ws.append(list(r))
wb.save(f"{OUT}/附件04_收入确认与核验规则.xlsx")

# ---------------- 附件05 汇率参数 ----------------
wb = Workbook(); ws = wb.active; ws.title = "汇率参数"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验项目 · 附件05 汇率与结算参数（1单位外币=USD）"])
ws.append(["币种", "2025-08月均", "2025-09月均", "2025-10月均"] + [f"{d}结算" for d in sorted(FX_SETTLE)])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for ccy in ["USD", "EUR", "GBP", "MXN"]:
    row = [ccy, FX_AVG[ccy]["2025-08"], FX_AVG[ccy]["2025-09"], FX_AVG[ccy]["2025-10"]]
    row += [FX_SETTLE[d][ccy] for d in sorted(FX_SETTLE)]
    ws.append(row)
ws.append([])
ws.append(["口径说明",
 "1) 月均汇率用于台账口径折算（按收入/退款发生月取当月均值）；结算汇率为平台回款结算日实际折算汇率，用于结算批次折算。",
 "2) 2025年美元指数走强，EUR/GBP/MXN月均汇率逐月下行；结算汇率普遍低于对应月均，形成汇兑折损。",
 "3) USD站点各列均为1.0。"])
wb.save(f"{OUT}/附件05_汇率与结算参数.xlsx")

# ---------------- derived.json ----------------
# 报表侧（含错）汇总 vs 真值汇总
def settle_report_sum(pred):
    return {k: round(sum(r[k] for r in settle_rows if pred(r)), 2)
            for k in ("confirm_usd", "net_usd")}

derived = {
    "ledger": {f"{s}|{dt.isoformat()}": v for (s, dt), v in ledger.items()},
    "settle_rows": settle_rows,
    "truth": truth,
    "ledger_oct": ledger_oct,
    "bridge": bridge,
    "refund_rows": refund_rows,
    "batch_true": [{"bid": b[0], "site": b[1], "d1": b[2].isoformat(), "d2": b[3].isoformat(),
                    "sd": b[4].isoformat()} for b in BATCHES_TRUE],
}
json.dump(derived, open(f"{TMP}/derived.json", "w"), ensure_ascii=False, indent=1, default=str)

# ---------------- 打印核对 ----------------
print("=" * 72)
print("台账10月净收入(USD)：")
for s in SITE_ORDER:
    print(f"  {s:16s} net_local={ledger_oct[s]['net_local']:>14,.2f} {SITES[s]['ccy']}  net_usd={ledger_oct[s]['net_usd']:>12,.2f}")
print("桥接分解（真值）：")
for s in SITE_ORDER:
    b = bridge[s]
    verified = round(b["ledger_oct_usd"] + b["prior_usd"] - b["transit_usd"] + b["fx_diff_usd"], 2)
    print(f"  {s:16s} ledger={b['ledger_oct_usd']:>11,.2f} +prior={b['prior_usd']:>10,.2f} -transit={b['transit_usd']:>10,.2f} +fx={b['fx_diff_usd']:>9,.2f} = {verified:>11,.2f}")
print("=" * 72)
# 真值结算侧合计（10月批次, 销售确认USD）
true_confirm = 0.0
for bid, s_, d1, d2, sd in BATCHES_TRUE:
    if sd.month == 10:
        sales, ref = batch_amounts(s_, d1, d2)
        true_confirm += (sales - ref) * fx_settle(SITES[s_]["ccy"], sd.isoformat())
print(f"真值10月结算销售确认USD合计 = {true_confirm:,.2f}")
rep_confirm = sum(r["confirm_usd"] for r in settle_rows)
print(f"报表10月结算销售确认USD合计(含错/重) = {rep_confirm:,.2f}")
# 报表行数与错误
print("报表批次数:", len(settle_rows), "错误标记:", [(r['bid'], r['err']) for r in settle_rows if r['err']])
print("退款行数:", len(refund_rows))
