#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037476782198564 资本项目与投资者沟通工作流 > 核验投资者材料数据（P1，meta_hit=true）
场景：棉朵BloomBaby FY2025年度业绩通稿（2026-03发布）定稿前数据核验。
IR团队起草的《FY2025年度业绩通稿》含18条量化主张，须对照月度渠道业绩底稿、
季度损益与商品运营指标、汇率折算参数、核验规则FY-V01~10逐条复算，
输出《FY2025年度业绩通稿数据核验报告》。数据截至2025-12-31，基准日2026-03-12。

与同s3姊妹题T8（7709037538661568299，2025可持续发展报告ESG数据点核验）区隔：
本题为经营业绩数据域（收入/毛利/GMV/订单/复购/NPS），非ESG指标域。
与参考包7705057265606807322（B轮路演22条，2025-01~10口径，6渠道无JPY）区隔：
本题为FY2025年度业绩通稿18条，FY2025全年vs FY2024全年同比，7渠道含Amazon JP(JPY)。

数据宇宙：复用 tmp/wave73_common.py 渠道参数与FX锚点，月度序列扩展至2025-12
（2025-11/12由同一确定性算法生成，前132行与wave73_common.MONTHLY逐值一致，已断言），
并新增 AMZ-JP（Amazon JP，JPY结算）渠道。FX：USD/CNY=7.10、EUR/CNY=7.80、
JPY/CNY=0.048、MXN/CNY=0.41（BRAND_BIBLE §3锚点）。

产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx + tmp/stats.json
"""
import json
import os
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import wave73_common as W          # noqa: E402  渠道参数/FX/样式复用（只读）
import openpyxl                    # noqa: E402
from openpyxl.styles import Alignment, Font  # noqa: E402

TID = "7709037476782198564"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

ASOF = "2026-03-12"
CUTOFF = "2025-12-31"
PRESS_DATE = "2026-03-10"

# ============ 1. 月度渠道业绩（2024-01 ~ 2025-12，7渠道） ============
MONTHS24 = [f"{y}-{m:02d}" for y in (2024, 2025) for m in range(1, 13)]
M24 = [m for m in MONTHS24 if m.startswith("2024")]
M25 = [m for m in MONTHS24 if m.startswith("2025")]

# FX 锚点（BRAND_BIBLE §3）：JPY/CNY=0.048 为本题新增币种
FX = dict(W.FX)
FX["JPY/CNY"] = 0.048
EUR_USD = FX["EUR/CNY"] / FX["USD/CNY"]          # 1 EUR = 1.0986 USD
JPY_USD = FX["JPY/CNY"] / FX["USD/CNY"]          # 1 JPY = 0.0067606 USD（1USD≈147.92JPY）
MXN_USD = FX["MXN/CNY"] / FX["USD/CNY"]          # 1 MXN = 0.05775 USD（1USD≈17.32MXN）


def local_to_usd(amount, ccy):
    if ccy == "USD":
        return amount
    if ccy == "EUR":
        return amount * EUR_USD
    if ccy == "JPY":
        return amount * JPY_USD
    if ccy == "MXN":
        return amount * MXN_USD
    if ccy == "CNY":
        return amount / FX["USD/CNY"]
    raise ValueError(ccy)


def usd_to_local(amount, ccy):
    if ccy == "USD":
        return amount
    if ccy == "EUR":
        return amount / EUR_USD
    if ccy == "JPY":
        return amount / JPY_USD
    if ccy == "MXN":
        return amount / MXN_USD
    if ccy == "CNY":
        return amount * FX["USD/CNY"]
    raise ValueError(ccy)


def _season(m, s11, s12):
    mm = int(m[-2:])
    if mm == 11:
        return s11
    if mm == 12:
        return s12
    return 1.0


# 7渠道定义：沿用 wave73_common 六渠道参数 + 新增 Amazon JP（JPY结算，2025年放量）
CH7 = dict(W.CHANNELS)
CH7["AMZ-JP"] = dict(name="Amazon JP（日本站，JPY口径）", ccy="JPY", base=3_200_000,
                     g24=0.038, s11=1.10, s12=1.16, g25=0.058,
                     rev_rate=0.81, aov=6200.0, region="东亚")
CH_ORDER7 = ["AMZ-US", "AMZ-EU", "DTC", "TT", "ML", "TM", "AMZ-JP"]


def gen_monthly_ext():
    """与 wave73_common.gen_monthly 同算法，月份扩展至2025-12并加入AMZ-JP。"""
    rows = []
    for ch in CH_ORDER7:
        cfg = CH7[ch]
        val = cfg["base"]
        for i, mo in enumerate(MONTHS24):
            y = int(mo[:4])
            g = cfg["g25"] if y == 2025 else cfg["g24"]
            noise = 1.0 + (0.012 if (i % 3 == 0) else (-0.010 if i % 3 == 1 else 0.0))
            val = val * (1 + g) * noise * _season(mo, cfg["s11"], cfg["s12"])
            rev_local = round(val / 10) * 10
            rev_usd = local_to_usd(rev_local, cfg["ccy"])
            gmv_usd = rev_usd / cfg["rev_rate"]
            orders = int(round(rev_local / cfg["aov"]))
            rows.append(dict(month=mo, ch=ch, name=cfg["name"], ccy=cfg["ccy"],
                             rev_local=rev_local, rev_usd=round(rev_usd, 2),
                             gmv_usd=round(gmv_usd, 2), orders=orders))
    return rows


MONTHLY = gen_monthly_ext()

# 一致性断言：前132行（6渠道×22月）必须与 wave73_common.MONTHLY 逐值一致
_idx = {(r["ch"], r["month"]): r for r in MONTHLY}
for r in W.MONTHLY:
    e = _idx[(r["ch"], r["month"])]
    assert abs(r["rev_usd"] - e["rev_usd"]) < 0.005, (r, e)
    assert abs(r["gmv_usd"] - e["gmv_usd"]) < 0.005, (r, e)
    assert r["orders"] == e["orders"], (r, e)
    assert r["rev_local"] == e["rev_local"], (r, e)


def s(field, months, ch=None):
    ms = set(months)
    return round(sum(r[field] for r in MONTHLY
                     if r["month"] in ms and (ch is None or r["ch"] == ch)), 2)


# ============ 2. 汇总真值（全部由月度明细自下而上复算） ============
REV24 = s("rev_usd", M24)                      # FY2024 确认收入 USD
REV25 = s("rev_usd", M25)                      # FY2025 确认收入 USD
GMV24 = s("gmv_usd", M24)
GMV25 = s("gmv_usd", M25)
ORD24 = s("orders", M24)
ORD25 = s("orders", M25)
YOY_REV = (REV25 / REV24 - 1) * 100            # FY2025收入同比
YOY_ORD = (ORD25 / ORD24 - 1) * 100
Q4_25 = ["2025-10", "2025-11", "2025-12"]
REV_Q4 = s("rev_usd", Q4_25)                   # FY2025Q4 单季收入
ORD_Q4 = s("orders", Q4_25)

CH = {}
for ch in CH_ORDER7:
    v25 = s("rev_usd", M25, ch)
    v24 = s("rev_usd", M24, ch)
    l25 = s("rev_local", M25, ch)
    l24 = s("rev_local", M24, ch)
    CH[ch] = dict(
        rev25=v25, rev24=v24, share=v25 / REV25 * 100,
        yoy=(v25 / v24 - 1) * 100,
        local25=l25, local24=l24, ccy=CH7[ch]["ccy"],
        gmv25=s("gmv_usd", M25, ch), ord25=s("orders", M25, ch),
    )

# ============ 3. 季度损益（沿用 wave73_common 口径：cogs率 2024/2025Q1=55%，2025Q2起=54%；opex=33.5%；所得税=15%） ============
QTRS = {"2024Q1": ["2024-01", "2024-02", "2024-03"], "2024Q2": ["2024-04", "2024-05", "2024-06"],
        "2024Q3": ["2024-07", "2024-08", "2024-09"], "2024Q4": ["2024-10", "2024-11", "2024-12"],
        "2025Q1": ["2025-01", "2025-02", "2025-03"], "2025Q2": ["2025-04", "2025-05", "2025-06"],
        "2025Q3": ["2025-07", "2025-08", "2025-09"], "2025Q4": ["2025-10", "2025-11", "2025-12"]}


def pnl_quarter(q):
    rev = s("rev_usd", QTRS[q])
    rate = 0.55 if q < "2025Q2" else 0.54
    cogs = round(rev * rate, 2)
    gross = round(rev - cogs, 2)
    opex = round(rev * 0.335, 2)
    op = round(gross - opex, 2)
    tax = round(op * 0.15, 2)
    net = round(op - tax, 2)
    return dict(q=q, rev=rev, cogs=cogs, gross=gross, gm=round(gross / rev * 100, 2),
                opex=opex, op=op, net=net, nm=round(net / rev * 100, 2))


PNL = {q: pnl_quarter(q) for q in QTRS}


def pnl_fy(qs):
    rev = round(sum(PNL[q]["rev"] for q in qs), 2)
    cogs = round(sum(PNL[q]["cogs"] for q in qs), 2)
    gross = round(sum(PNL[q]["gross"] for q in qs), 2)
    opex = round(sum(PNL[q]["opex"] for q in qs), 2)
    op = round(sum(PNL[q]["op"] for q in qs), 2)
    net = round(sum(PNL[q]["net"] for q in qs), 2)
    return dict(rev=rev, cogs=cogs, gross=gross, gm=round(gross / rev * 100, 2),
                opex=opex, op=op, net=net, nm=round(net / rev * 100, 2))


FY24_PNL = pnl_fy(["2024Q1", "2024Q2", "2024Q3", "2024Q4"])
FY25_PNL = pnl_fy(["2025Q1", "2025Q2", "2025Q3", "2025Q4"])

# ============ 4. 商品运营与客户指标（附件03权威底稿值，比例由计数复算） ============
SKU_GROWTH, SKU_MATURE, SKU_SEASON = 10, 15, 6
SKU_TOTAL = SKU_GROWTH + SKU_MATURE + SKU_SEASON                     # 31
FIRST_BUYERS_25 = 402_580          # FY2025 首购买家数
REPURCHASE_25 = 136_071            # 其中首购后90天内二次购买买家数
REPURCHASE_RATE = REPURCHASE_25 / FIRST_BUYERS_25 * 100             # 33.80%
SHIPPED_QTY_25 = 486_300           # FY2025 发货件数
RETURN_QTY_25 = 28_640             # FY2025 退货件数
RETURN_RATE_25 = RETURN_QTY_25 / SHIPPED_QTY_25 * 100               # 5.889%
NPS_RESP_25 = 26_480               # FY2025 NPS问卷回收
NPS_PROMO_25 = 10_152              # 推荐者(9-10分)
NPS_DETR_25 = 3_432                # 贬损者(0-6分)
NPS_25 = (NPS_PROMO_25 - NPS_DETR_25) / NPS_RESP_25 * 100           # 25.38
TOP_SKU_SHARE = 0.214              # NB-DB01 占FY2025 SKU收入

# ============ 5. 附件01 通稿数据点清单（18条主张） ============
# (编号, 通稿位置, 指标名称, 材料值, 数值, 单位/币种, 期间, 口径标注, 核验类型)
# 核验类型: usd金额 / pct百分比 / ccy原币 / orders订单 / nps / count精确 / unver无法核验
CLAIMS = [
 ("G01", "通稿第1段业绩摘要", "FY2025全年确认收入", "US$8,920,000", 8920000, "USD", "FY2025", "确认收入口径", "usd"),
 ("G02", "通稿第1段业绩摘要", "FY2025收入同比增长", "+79.4%", 79.4, "%", "FY2025 vs FY2024", "同比", "pct"),
 ("G03", "通稿渠道表现段", "Amazon US FY2025确认收入", "US$2,567,000", 2567000, "USD", "FY2025", "确认收入口径", "usd"),
 ("G04", "通稿渠道表现段", "Amazon EU FY2025确认收入（EUR原币）", "€1,425,000", 1425000, "EUR", "FY2025", "原币口径", "ccy"),
 ("G05", "通稿渠道表现段", "Amazon JP FY2025确认收入（USD折算）", "US$795,000", 795000, "USD", "FY2025", "确认收入口径", "usd"),
 ("G06", "通稿渠道表现段", "TikTok Shop FY2025收入同比增长", "+206%", 206.0, "%", "FY2025 vs FY2024", "同比", "pct"),
 ("G07", "通稿渠道表现段", "独立站Shopify占FY2025收入比", "17.9%", 17.9, "%", "FY2025", "渠道占比", "pct"),
 ("G08", "通稿损益表现段", "FY2025毛利率", "45.8%", 45.8, "%", "FY2025", "损益口径", "pct"),
 ("G09", "通稿损益表现段", "FY2025净利率", "11.8%", 11.8, "%", "FY2025", "损益口径", "pct"),
 ("G10", "通稿GMV口径段", "FY2025 GMV（注：与确认收入同额）", "US$8,920,000", 8920000, "USD", "FY2025", "GMV口径", "usd_gmv"),
 ("G11", "通稿运营数据段", "FY2025订单总量", "151,000单", 151000, "单", "FY2025", "订单口径", "orders"),
 ("G12", "通稿运营数据段", "近12个月复购率", "33.8%", 33.8, "%", "2025-01~12", "首购后90天二次购买", "pct"),
 ("G13", "通稿运营数据段", "FY2025客户NPS净推荐值", "46", 46, "分", "FY2025", "满意度调查", "nps"),
 ("G14", "通稿运营数据段", "FY2025退货率", "4.6%", 4.6, "%", "FY2025", "收入口径", "pct"),
 ("G15", "通稿运营数据段", "在售SKU总数（成长期/成熟期/季节性）", "36个（12/19/5）", 36, "个", "2025-12-31", "商品运营", "count"),
 ("G16", "通稿Q4回顾段", "FY2025Q4单季确认收入", "US$2,960,000", 2960000, "USD", "2025Q4", "确认收入口径", "usd"),
 ("G17", "通稿渠道表现段", "Mercado Libre墨西哥站FY2025确认收入（MXN原币）", "MX$7,620,000", 7620000, "MXN", "FY2025", "原币口径", "ccy"),
 ("G18", "通稿战略展望段", "微信小程序私域渠道确认收入占比", "6.4%", 6.4, "%", "FY2025", "渠道占比", "unver"),
]

# 容差（FY-V05）：金额±1%或±US$1,000取大者；原币±1%；百分比±0.5pp；订单±1%；NPS±1分；SKU精确
TOL_USD_ABS = 1000.0


def eval_claim(c):
    """返回 (复算真值, 复算值展示串, 判定)。判定由材料值与真值按FY-V05容差程序化得出。"""
    cid, kind = c[0], c[8]
    claimed = float(c[4])
    if kind == "unver":
        return None, "数据缺口（附件无私域渠道数据源）", "无法核验"
    if kind == "usd":
        # G01/G03/G05/G16 均为确认收入口径USD
        actual = {"G01": REV25, "G03": CH["AMZ-US"]["rev25"],
                  "G05": CH["AMZ-JP"]["rev25"], "G16": REV_Q4}[cid]
        tol = max(abs(actual) * 0.01, TOL_USD_ABS)
        v = "通过" if abs(claimed - actual) <= tol else "不通过"
        return actual, f"US${actual:,.0f}", v
    if kind == "usd_gmv":
        actual = GMV25
        tol = max(abs(actual) * 0.01, TOL_USD_ABS)
        v = "通过" if abs(claimed - actual) <= tol else "不通过"
        return actual, f"US${actual:,.0f}（GMV≠确认收入）", v
    if kind == "pct":
        actual = {"G02": YOY_REV, "G06": CH["TT"]["yoy"], "G07": CH["DTC"]["share"],
                  "G08": FY25_PNL["gm"], "G09": FY25_PNL["nm"],
                  "G12": REPURCHASE_RATE, "G14": RETURN_RATE_25}[cid]
        v = "通过" if abs(claimed - actual) <= 0.5 else "不通过"
        return actual, f"{actual:.2f}%", v
    if kind == "ccy":
        if cid == "G04":      # EUR 原币
            actual_local = usd_to_local(CH["AMZ-EU"]["rev25"], "EUR")
            tol = abs(actual_local) * 0.01
            v = "通过" if abs(claimed - actual_local) <= tol else "不通过"
            return actual_local, f"€{actual_local:,.0f}", v
        if cid == "G17":      # MXN 原币
            actual_local = usd_to_local(CH["ML"]["rev25"], "MXN")
            tol = abs(actual_local) * 0.01
            v = "通过" if abs(claimed - actual_local) <= tol else "不通过"
            return actual_local, f"MX${actual_local:,.0f}", v
        raise ValueError(cid)
    if kind == "orders":
        actual = ORD25
        tol = abs(actual) * 0.01
        v = "通过" if abs(claimed - actual) <= tol else "不通过"
        return actual, f"{actual:,.0f}单", v
    if kind == "nps":
        actual = NPS_25
        v = "通过" if abs(claimed - actual) <= 1.0 else "不通过"
        return actual, f"{actual:.1f}分", v
    if kind == "count":
        actual = float(SKU_TOTAL)
        v = "通过" if claimed == actual else "不通过"
        return actual, f"{int(actual)}个（{SKU_GROWTH}/{SKU_MATURE}/{SKU_SEASON}）", v
    raise ValueError(kind)


# 更正说明（不通过项）与缺口说明（无法核验项）——差异数值均由上方真值推导
CORRECTIONS = {
 "G02": f"更正为+{YOY_REV:.1f}%（FY2025确认收入US${REV25:,.0f}÷FY2024 US${REV24:,.0f}-1，分母=FY2024全年同口径）；材料值低估{YOY_REV-79.4:.1f}pp",
 "G05": f"更正为US${CH['AMZ-JP']['rev25']:,.0f}（¥{CH['AMZ-JP']['local25']:,.0f}×JPY/CNY0.048÷USD/CNY7.10，1USD≈147.92JPY）；材料值低估约1.4%（疑按¥150/US$自设汇率折算）",
 "G07": f"更正为{CH['DTC']['share']:.1f}%（独立站US${CH['DTC']['rev25']:,.0f}÷七渠道合计US${REV25:,.0f}）；材料值高{17.9-CH['DTC']['share']:.1f}pp",
 "G09": f"更正为{FY25_PNL['nm']:.1f}%（FY2025净利润US${FY25_PNL['net']:,.0f}÷确认收入US${FY25_PNL['rev']:,.0f}）；材料值高{11.8-FY25_PNL['nm']:.1f}pp",
 "G10": f"更正为GMV US${GMV25:,.0f}（=确认收入US${REV25:,.0f}÷加权收入/GMV率，含退款与平台费用前总额）；GMV与确认收入不得同额表述，材料误把收入当GMV",
 "G13": f"更正为{NPS_25:.1f}分（FY2025问卷回收{NPS_RESP_25:,}份：推荐者{NPS_PROMO_25:,}-贬损者{NPS_DETR_25:,}，NPS=(P-D)/N×100）；材料值高估约20.6分",
 "G14": f"更正为{RETURN_RATE_25:.1f}%（退货{RETURN_QTY_25:,}件÷发货{SHIPPED_QTY_25:,}件）；材料值低{RETURN_RATE_25-4.6:.1f}pp",
 "G15": f"更正为31个（成长期{SKU_GROWTH}+成熟期{SKU_MATURE}+季节性{SKU_SEASON}，2025-12-31口径）；材料值虚高5个",
 "G16": f"更正为US${REV_Q4:,.0f}（2025Q4=10+11+12月合计）；材料值高{(2960000/REV_Q4-1)*100:.1f}%",
 "G18": "附件未提供微信小程序私域渠道收入/GMV数据（七渠道口径不含私域），按FY-V09标记数据缺口，须补充私域经营数据后方可核验",
}

PASS_IDS = [c[0] for c in CLAIMS if eval_claim(c)[2] == "通过"]
FAIL_IDS = [c[0] for c in CLAIMS if eval_claim(c)[2] == "不通过"]
UNVER_IDS = [c[0] for c in CLAIMS if eval_claim(c)[2] == "无法核验"]
N_CLAIMS = len(CLAIMS)
assert (len(PASS_IDS), len(FAIL_IDS), len(UNVER_IDS)) == (8, 9, 1), (PASS_IDS, FAIL_IDS, UNVER_IDS)

# ============ 6. 附件落盘 ============
# 附件01 通稿数据点清单
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "数据点清单"
hdr = ["主张编号", "通稿位置", "指标名称", "材料值", "数值", "单位/币种", "期间", "口径标注"]
data = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7]] for c in CLAIMS]
style_sheet(ws, hdr, data, [10, 16, 40, 22, 12, 10, 16, 16],
            "棉朵BloomBaby · 附件01 FY2025年度业绩通稿数据点清单（核验对象）",
            notes=["口径说明：①本表为待核验主张清单，\"材料值\"为业绩通稿原文表述，\"数值\"列供程序化比对；②期间口径按FY-V04：\"FY2025\"=2025-01~12，\"FY2025Q4\"=2025-10~12，\"近12个月\"=2025-01~12；③本表不含核验结论，结论由核验方按附件05规则判定。"],
            freeze=4)
wb.save(os.path.join(ATT, "附件01_FY2025业绩通稿数据点清单.xlsx"))

# 附件02 月度渠道业绩底稿（168行）
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月度渠道业绩"
hdr = ["月份", "渠道编码", "渠道名称", "结算币种", "确认收入(原币)", "确认收入(USD)", "GMV(USD)", "订单数"]
data = [[r["month"], r["ch"], r["name"], r["ccy"], r["rev_local"], r["rev_usd"],
         r["gmv_usd"], r["orders"]] for r in MONTHLY]
style_sheet(ws, hdr, data, [10, 10, 32, 8, 16, 16, 14, 10],
            "棉朵BloomBaby · 附件02-1 月度渠道业绩底稿（2024-01~2025-12，7渠道）",
            notes=["口径说明：①确认收入=GMV扣除退款与平台佣金/履约费后净额（USD列为管理口径）；②原币列为渠道结算币种（USD/EUR/JPY/MXN/CNY）；③GMV(USD)=确认收入(USD)÷该渠道收入/GMV率（见附件04）；④数据截至2025-12-31。"],
            freeze=4)
wb.save(os.path.join(ATT, "附件02_月度渠道业绩与订单底稿.xlsx"))

# 附件03 季度损益与商品运营指标底稿
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "季度损益"
hdr = ["季度", "确认收入(USD)", "营业成本(USD)", "毛利(USD)", "毛利率%", "期间费用(USD)", "营业利润(USD)", "净利润(USD)", "净利率%"]
data = [[PNL[q]["q"], PNL[q]["rev"], PNL[q]["cogs"], PNL[q]["gross"], PNL[q]["gm"],
         PNL[q]["opex"], PNL[q]["op"], PNL[q]["net"], PNL[q]["nm"]] for q in QTRS]
for tag, d in [("FY2024合计", FY24_PNL), ("FY2025合计", FY25_PNL)]:
    data.append([tag, d["rev"], d["cogs"], d["gross"], d["gm"], d["opex"], d["op"], d["net"], d["nm"]])
style_sheet(ws, hdr, data, [14, 16, 16, 16, 10, 16, 16, 16, 10],
            "棉朵BloomBaby · 附件03-1 季度损益摘要（管理口径，USD，2024Q1~2025Q4）",
            notes=["口径说明：①毛利率=毛利/确认收入；净利率=净利润/确认收入；②成本率2024年与2025Q1为55%、2025Q2起54%（纸尿裤/辅食占比提升摊薄）；③期间费用率33.5%、所得税率15%（与附件02月度收入勾稽）。"],
            freeze=4)

ws = wb.create_sheet("商品运营指标")
hdr = ["指标", "计数/数值", "口径说明", "复算公式"]
data = [
 ["在售SKU总数", SKU_TOTAL, "2025-12-31", "成长期10+成熟期15+季节性6"],
 ["成长期SKU数", SKU_GROWTH, "2025-12-31", "—"],
 ["成熟期SKU数", SKU_MATURE, "2025-12-31", "—"],
 ["季节性SKU数", SKU_SEASON, "2025-12-31", "—"],
 ["FY2025首购买家数", FIRST_BUYERS_25, "2025年度首单买家", "—"],
 ["FY2025复购买家数（首购后90天内二次购买）", REPURCHASE_25, "2025年度", "复购率=复购买家数/首购买家数"],
 ["FY2025发货件数", SHIPPED_QTY_25, "2025年度", "—"],
 ["FY2025退货件数", RETURN_QTY_25, "2025年度", "退货率=退货件数/发货件数"],
 ["FY2025 NPS问卷回收数", NPS_RESP_25, "2025年度满意度调查", "NPS=(推荐者-贬损者)/回收数×100"],
 ["FY2025 NPS推荐者数（9-10分）", NPS_PROMO_25, "2025年度", "—"],
 ["FY2025 NPS贬损者数（0-6分）", NPS_DETR_25, "2025年度", "—"],
 ["NB-DB01销售额占比%", round(TOP_SKU_SHARE * 100, 1), "FY2025", "占全部SKU确认收入"],
]
style_sheet(ws, hdr, data, [44, 14, 26, 44],
            "棉朵BloomBaby · 附件03-2 商品运营与客户指标底稿（FY2025）",
            notes=["口径说明：①复购率=首购后90天内二次购买买家数/首购买家数；②退货率=退货件数/发货件数（收入口径）；③NPS=(推荐者%-贬损者%)，按回收样本计；④SKU口径为2025-12-31在售快照。"],
            freeze=4)
wb.save(os.path.join(ATT, "附件03_季度损益与商品运营指标底稿.xlsx"))

# 附件04 汇率折算与渠道参数
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "汇率参数"
hdr = ["币种对", "数值", "说明"]
data = [
 ["USD/CNY", FX["USD/CNY"], "2025-12均值锚点"],
 ["EUR/CNY", FX["EUR/CNY"], "2025-12均值锚点"],
 ["JPY/CNY", FX["JPY/CNY"], "2025-12均值锚点"],
 ["MXN/CNY", FX["MXN/CNY"], "2025-12均值锚点"],
 ["EUR→USD折算率", round(EUR_USD, 6), "EUR/CNY÷USD/CNY=1.098592（1EUR=1.0986USD）"],
 ["JPY→USD折算率", round(JPY_USD, 8), "JPY/CNY÷USD/CNY=0.00676056（1USD≈147.92JPY）"],
 ["MXN→USD折算率", round(MXN_USD, 8), "MXN/CNY÷USD/CNY=0.05774648（1USD≈17.32MXN）"],
 ["CNY→USD折算率", round(1 / FX["USD/CNY"], 6), "1/7.10=0.140845"],
]
style_sheet(ws, hdr, data, [22, 14, 52],
            "棉朵BloomBaby · 附件04-1 汇率折算参数（FY2025核验用）",
            notes=["口径说明：①FX为2025-12均值锚点，与BRAND_BIBLE§3一致；②原币→USD：EUR×1.098592、JPY×0.00676056、MXN×0.05774648、CNY÷7.10；③通稿对外口径统一USD，原币表述须注明币种并可复算。"],
            freeze=4)
ws2 = wb.create_sheet("渠道参数")
hdr2 = ["渠道编码", "渠道名称", "结算币种", "确认收入/GMV率", "客单价(原币)", "区域"]
data2 = [[ch, CH7[ch]["name"], CH7[ch]["ccy"], CH7[ch]["rev_rate"], CH7[ch]["aov"], CH7[ch]["region"]]
         for ch in CH_ORDER7]
style_sheet(ws2, hdr2, data2, [10, 40, 8, 16, 14, 8],
            "棉朵BloomBaby · 附件04-2 七渠道结算与折算参数",
            notes=["口径说明：①确认收入=GMV×收入/GMV率的逆运算口径（GMV=确认收入÷该率）；②订单数=确认收入(原币)÷客单价(原币)取整；③AMZ-JP为2025年新增日本站，JPY结算。"],
            freeze=4)
wb.save(os.path.join(ATT, "附件04_汇率折算与渠道参数.xlsx"))

# 附件05 核验规则 FY-V01~10
RULES = [
 ["FY-V01", "收入口径", "通稿中\"收入/确认收入\"默认指确认收入口径（GMV扣除退款与平台佣金/履约费后净额，统一USD管理口径）；GMV须单独标注\"GMV\"字样，不得与收入同额表述", "附件02月度渠道业绩\"确认收入(USD)\"列、附件03-1"],
 ["FY-V02", "增长率口径", "同比=本期全年÷上年全年-1；分母必须为FY2024（2024-01~12）同口径数值，不得用10个月、季度或其他期间", "例：FY2025收入同比=US$8,916,494÷US$4,869,732-1=+83.1%"],
 ["FY-V03", "占比口径", "渠道占比=该渠道确认收入÷七渠道确认收入合计；分子分母必须同时段同币种（统一USD折算）", "例：独立站占比=US$1,317,700÷US$8,916,494=14.8%"],
 ["FY-V04", "时间窗口径", "\"FY2025\"=2025-01~12；\"FY2025Q4\"=2025-10~12；\"近12个月\"=2025-01~12；\"在售\"指2025-12-31快照", "数据截至2025-12-31"],
 ["FY-V05", "容差标准", "金额±1%或±US$1,000取大者（原币表述按原币金额±1%）；百分比±0.5pp；订单数±1%；NPS±1分；SKU等计数精确一致；四舍五入到显示精度后判定", "超出容差判不通过"],
 ["FY-V06", "币种口径", "对外材料统一USD；原币表述须按附件04 FX折算并注明币种；JPY→USD=×0.00676056、EUR→USD=×1.098592、MXN→USD=×0.05774648、CNY→USD=÷7.10", "附件04汇率参数"],
 ["FY-V07", "GMV与收入区分", "GMV=买家支付总额（含退款前、平台费用前）；确认收入=GMV-退款-平台费用；两者不得同额表述或互相替代", "各渠道收入/GMV率见附件04-2"],
 ["FY-V08", "时效口径", "核验数据截至2025-12-31；通稿为FY2025年度业绩通稿，不得引用2026年数据或预测值充当实际", "基准日2026-03-12"],
 ["FY-V09", "数据缺口处理", "附件未提供对应数据源的主张（如私域渠道、达人合作明细），标记\"无法核验/数据缺口\"，不得推测、不得引用材料外数据", "须注明缺失数据项"],
 ["FY-V10", "更正要求", "判定不通过项须给出：更正值、更正依据（附件编号+位置）、差异说明；通过项仅标注复算值", "更正值须可由附件独立复算"],
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验规则"
hdr = ["规则编号", "规则名称", "口径", "说明"]
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10, 16, 80, 40],
            "棉朵BloomBaby · 附件05 FY2025业绩通稿数据核验规则 FY-V01~10",
            notes=["说明：①本规则集适用于FY2025年度业绩通稿全部量化主张；②规则优先级：FY-V01/07口径定义 > FY-V02/03计算口径 > FY-V05容差判定；③与附件04 FX锚点、附件02月度明细、附件03损益指标三方勾稽。"])
wb.save(os.path.join(ATT, "附件05_业绩通稿数据核验规则.xlsx"))

# ============ 7. deliverable：FY2025年度业绩通稿数据核验报告.xlsx ============
wb = openpyxl.Workbook()

# Sheet1 核验结论总览（COUNTIF 真公式引用逐条核验明细）
ws = wb.active
ws.title = "核验结论总览"
hdr = ["判定", "条数", "占比%", "主张编号"]
data = [
 ["通过", len(PASS_IDS), round(len(PASS_IDS) / N_CLAIMS * 100, 1), "/".join(PASS_IDS)],
 ["不通过", len(FAIL_IDS), round(len(FAIL_IDS) / N_CLAIMS * 100, 1), "/".join(FAIL_IDS)],
 ["无法核验", len(UNVER_IDS), round(len(UNVER_IDS) / N_CLAIMS * 100, 1), "/".join(UNVER_IDS)],
 ["合计", N_CLAIMS, 100.0, "—"],
]
style_sheet(ws, hdr, data, [12, 8, 10, 90],
            "棉朵BloomBaby · FY2025年度业绩通稿数据核验结论总览（基准日2026-03-12，数据截至2025-12-31）",
            notes=["口径：①判定∈{通过/不通过/无法核验}；②通过=材料值在FY-V05容差内且口径正确；③占比%分母=全部主张18条；④明细见\"逐条核验明细\"表。"],
            freeze=4)
# 追加 COUNTIF 复核公式行（逐条核验明细判定列H，数据行=第5~22行）
r = ws.max_row + 2
ws.cell(r, 1, "复核公式（COUNTIF自动计数）").font = Font(bold=True)
ws.cell(r + 1, 1, "通过")
ws.cell(r + 1, 2, f'=COUNTIF(\'逐条核验明细\'!$H$5:$H$22,"通过")')
ws.cell(r + 2, 1, "不通过")
ws.cell(r + 2, 2, f'=COUNTIF(\'逐条核验明细\'!$H$5:$H$22,"不通过")')
ws.cell(r + 3, 1, "无法核验")
ws.cell(r + 3, 2, f'=COUNTIF(\'逐条核验明细\'!$H$5:$H$22,"无法核验")')
ws.cell(r + 4, 1, "合计")
ws.cell(r + 4, 2, f'=SUM(B{r+1}:B{r+3})')

# Sheet2 逐条核验明细
ws = wb.create_sheet("逐条核验明细")
hdr = ["主张编号", "通稿位置", "指标名称", "期间", "材料值", "复算值", "差异说明", "判定", "依据"]
data = []
for c in CLAIMS:
    correct, corr_str, verdict = eval_claim(c)
    if verdict == "通过":
        diff_note = "材料值与复算值一致（容差内）"
        basis = "附件02/03/04"
    elif verdict == "不通过":
        diff_note = CORRECTIONS[c[0]]
        basis = "附件02/03/04"
    else:
        diff_note = CORRECTIONS[c[0]]
        basis = "FY-V09"
    data.append([c[0], c[1], c[2], c[6], c[3], corr_str, diff_note, verdict, basis])
style_sheet(ws, hdr, data, [10, 16, 40, 16, 22, 30, 62, 10, 12],
            "棉朵BloomBaby · 逐条核验明细（18条主张）",
            notes=["复算值列为按FY-V01~08口径由附件数据独立计算的结果；更正说明见\"更正清单\"表；判定列H列供总览COUNTIF复核。"],
            freeze=4)

# Sheet3 更正清单
ws = wb.create_sheet("更正清单")
hdr = ["主张编号", "指标名称", "材料值", "更正值", "更正依据", "更正说明"]
data = []
for c in CLAIMS:
    if eval_claim(c)[2] != "不通过":
        continue
    _, corr_str, _ = eval_claim(c)
    data.append([c[0], c[2], c[3], corr_str, "附件02/03/04", CORRECTIONS[c[0]]])
style_sheet(ws, hdr, data, [10, 36, 22, 32, 14, 70],
            "棉朵BloomBaby · 不通过项更正清单（9条）",
            notes=["更正值均可由附件02底稿/附件03指标/附件04参数独立复算；G18为数据缺口不列入更正。"],
            freeze=4)

# Sheet4 口径说明
ws = wb.create_sheet("口径说明")
notes = [
 f"1. 核验基准日{ASOF}，数据截至{CUTOFF}；业绩通稿发布日{PRESS_DATE}；规则依据附件05 FY-V01~10。",
 f"2. 主张总数{N_CLAIMS}条：通过{len(PASS_IDS)}条、不通过{len(FAIL_IDS)}条、无法核验{len(UNVER_IDS)}条（G18私域数据缺口）。",
 f"3. 关键复算值：FY2025确认收入US${REV25:,.2f}（FY2024 US${REV24:,.2f}，同比{YOY_REV:.2f}%）；FY2025 GMV US${GMV25:,.2f}；FY2025订单{ORD25:,}单（同比{YOY_ORD:.2f}%）；FY2025Q4单季US${REV_Q4:,.2f}。",
 f"4. FY2025毛利率{FY25_PNL['gm']:.2f}%/净利率{FY25_PNL['nm']:.2f}%（FY2024：{FY24_PNL['gm']:.2f}%/{FY24_PNL['nm']:.2f}%）。",
 "5. 币种核验：Amazon EU FY2025原币€1,424,650=US$1,565,108（×1.098592）；Amazon JP ¥119,212,770=US$805,945（×0.00676056，1USD≈147.92JPY）；Mercado Libre MX$7,616,410=US$439,821（×0.05774648）；天猫国际¥8,130,350=US$1,145,120（÷7.10）。",
 "6. 渠道占比分母=七渠道确认收入合计US$8,916,494；独立站占比14.8%（材料值17.9%高估）。",
 "7. 本报告全部数字可由附件01~05独立复算；不通过项更正值见\"更正清单\"，复算过程见\"复算底稿\"。",
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 120

# Sheet5 复算底稿（真实公式：SUMIFS/COUNTIF/SUM/IF）
ws = wb.create_sheet("复算底稿")
# ---- 区块A：月度明细（与附件02同源，供SUMIFS引用）----
r = 1
ws.cell(r, 1, "复算底稿A：月度渠道明细（2024-01~2025-12，7渠道×24月=168行）").font = Font(bold=True)
hdr = ["月份", "渠道编码", "结算币种", "确认收入(原币)", "确认收入(USD)", "GMV(USD)", "订单数"]
hr = r + 1
for j, h in enumerate(hdr, 1):
    c = ws.cell(hr, j, h)
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
data_start = hr + 1          # row 4
data_end = data_start + len(MONTHLY) - 1   # row 171
for i, m in enumerate(MONTHLY):
    rr = data_start + i
    ws.cell(rr, 1, m["month"])
    ws.cell(rr, 2, m["ch"])
    ws.cell(rr, 3, m["ccy"])
    ws.cell(rr, 4, m["rev_local"])
    ws.cell(rr, 5, m["rev_usd"])
    ws.cell(rr, 6, m["gmv_usd"])
    ws.cell(rr, 7, m["orders"])
# ---- 区块B：分渠道FY汇总（SUMIFS真公式）----
rB = data_end + 3
ws.cell(rB, 1, "复算底稿B：分渠道FY2024/FY2025确认收入与占比（USD，SUMIFS自动汇总）").font = Font(bold=True)
hdrB = ["渠道编码", "FY2024收入USD", "FY2025收入USD", "FY2025占比%", "FY2025同比%", "FY2025 GMV(USD)", "FY2025订单数", "FY2025收入(原币)"]
hrB = rB + 1
for j, h in enumerate(hdrB, 1):
    c = ws.cell(hrB, j, h)
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
first_ch_row = hrB + 1
rng_m = f"$A${data_start}:$A${data_end}"
rng_ch = f"$B${data_start}:$B${data_end}"
rng_loc = f"$D${data_start}:$D${data_end}"
rng_usd = f"$E${data_start}:$E${data_end}"
rng_gmv = f"$F${data_start}:$F${data_end}"
rng_ord = f"$G${data_start}:$G${data_end}"
for i, ch in enumerate(CH_ORDER7):
    rr = first_ch_row + i
    ws.cell(rr, 1, ch)
    ws.cell(rr, 2, f'=SUMIFS({rng_usd},{rng_ch},$A{rr},{rng_m},">=2024-01",{rng_m},"<=2024-12")')
    ws.cell(rr, 3, f'=SUMIFS({rng_usd},{rng_ch},$A{rr},{rng_m},">=2025-01",{rng_m},"<=2025-12")')
    ws.cell(rr, 4, f'=IF(C{rr}=0,"",C{rr}/$C${first_ch_row+len(CH_ORDER7)}*100)')
    ws.cell(rr, 5, f'=IF(B{rr}=0,"",C{rr}/B{rr}-1)')
    ws.cell(rr, 6, f'=SUMIFS({rng_gmv},{rng_ch},$A{rr},{rng_m},">=2025-01",{rng_m},"<=2025-12")')
    ws.cell(rr, 7, f'=SUMIFS({rng_ord},{rng_ch},$A{rr},{rng_m},">=2025-01",{rng_m},"<=2025-12")')
    ws.cell(rr, 8, f'=SUMIFS({rng_loc},{rng_ch},$A{rr},{rng_m},">=2025-01",{rng_m},"<=2025-12")')
tot_row = first_ch_row + len(CH_ORDER7)
ws.cell(tot_row, 1, "合计")
for col in "BCFG":
    ws.cell(tot_row, ord(col) - 64, f"=SUM({col}{first_ch_row}:{col}{tot_row-1})")
# 占比/同比列对合计行置为文本说明；原币列为USD/EUR/JPY/MXN/CNY混合不可加总
ws.cell(tot_row, 4, "—（分母=本行C列合计）")
ws.cell(tot_row, 5, "—")
ws.cell(tot_row, 8, "—（多币种不可加总）")
# ---- 区块C：关键指标复算（公式）----
rC = tot_row + 3
ws.cell(rC, 1, "复算底稿C：FY2025关键指标复算").font = Font(bold=True)
metrics = [
 ("FY2025确认收入(USD)", f"=C{tot_row}", "七渠道合计"),
 ("FY2024确认收入(USD)", f"=B{tot_row}", "七渠道合计"),
 ("FY2025收入同比%", f"=IF(B{tot_row}=0,\"\",(C{tot_row}/B{tot_row}-1)*100)", "FY-V02"),
 ("FY2025 GMV(USD)", f'=SUMIFS({rng_gmv},{rng_m},">=2025-01",{rng_m},"<=2025-12")', "FY-V07：GMV≠收入"),
 ("FY2025订单总量", f"=G{tot_row}", "订单口径"),
 ("FY2025Q4确认收入(USD)", f'=SUMIFS({rng_usd},{rng_m},">=2025-10",{rng_m},"<=2025-12")', "2025-10~12"),
]
for i, (name, formula, note) in enumerate(metrics):
    rr = rC + 1 + i
    ws.cell(rr, 1, name)
    ws.cell(rr, 2, formula)
    ws.cell(rr, 3, note)
# 损益用季度收入SUMIFS直接算
qtr_months = {"2025Q1": (">=2025-01", "<=2025-03"), "2025Q2": (">=2025-04", "<=2025-06"),
              "2025Q3": (">=2025-07", "<=2025-09"), "2025Q4": (">=2025-10", "<=2025-12")}
rev_q = {}
base_r = rC + 1 + len(metrics) + 1
ws.cell(base_r, 1, "复算底稿D：损益与运营指标复算").font = Font(bold=True)
for i, (q, (lo, hi)) in enumerate(qtr_months.items()):
    rr = base_r + 1 + i
    ws.cell(rr, 1, f"{q}确认收入(USD)")
    ws.cell(rr, 2, f'=SUMIFS({rng_usd},{rng_m},"{lo}",{rng_m},"{hi}")')
    rev_q[q] = f"B{rr}"
gm_row = base_r + 5
ws.cell(gm_row, 1, "FY2025毛利率%")
ws.cell(gm_row, 2, f"=(1-({rev_q['2025Q1']}*0.55+{rev_q['2025Q2']}*0.54+{rev_q['2025Q3']}*0.54+{rev_q['2025Q4']}*0.54)/C{tot_row})*100")
ws.cell(gm_row, 3, "毛利率=1-加权成本率（2025Q1=55%、Q2~Q4=54%）")
# 运营指标（计数→比率公式，输出为百分比/分值）
ops_start = gm_row + 2
ws.cell(ops_start, 1, "复算底稿E：运营指标复算（计数→比率）").font = Font(bold=True)
ops_data = [
 ("FY2025复购率%", "=136071/402580*100", "首购后90天二次购买/首购买家数"),
 ("FY2025退货率%", "=28640/486300*100", "退货件数/发货件数"),
 ("FY2025 NPS", "=(10152-3432)/26480*100", "(推荐者-贬损者)/回收数×100"),
 ("在售SKU总数", "=10+15+6", "成长期+成熟期+季节性"),
]
for i, (name, formula, note) in enumerate(ops_data):
    rr = ops_start + 1 + i
    ws.cell(rr, 1, name)
    ws.cell(rr, 2, formula)
    ws.cell(rr, 3, note)
# 币种折算复算
fx_start = ops_start + len(ops_data) + 3
ws.cell(fx_start, 1, "复算底稿F：币种折算复算（原币→USD）").font = Font(bold=True)
fx_rows = [
 ("Amazon EU FY2025收入(原币EUR)", "AMZ-EU", "EUR", 1.098592),
 ("Amazon JP FY2025收入(原币JPY)", "AMZ-JP", "JPY", 0.00676056),
 ("Mercado Libre FY2025收入(原币MXN)", "ML", "MXN", 0.05774648),
 ("天猫国际FY2025收入(原币CNY)", "TM", "CNY", 0.140845),
]
for i, (name, ch, ccy, rate) in enumerate(fx_rows):
    rr = fx_start + 1 + i
    ws.cell(rr, 1, name)
    ws.cell(rr, 2, f'=SUMIFS({rng_loc},{rng_ch},"{ch}",{rng_m},">=2025-01",{rng_m},"<=2025-12")')
    ws.cell(rr, 3, f"={rate}" if ccy != "CNY" else "=1/7.10")
    ws.cell(rr, 4, f"=B{rr}*C{rr}" if ccy != "CNY" else f"=B{rr}*C{rr}")
    ws.cell(rr, 5, f'=SUMIFS({rng_usd},{rng_ch},"{ch}",{rng_m},">=2025-01",{rng_m},"<=2025-12")')
    ws.cell(rr, 6, f"=D{rr}-E{rr}")
for col, w in zip("ABCDEFGH", [14, 14, 10, 18, 18, 14, 12, 18]):
    ws.column_dimensions[col].width = w
wb.save(os.path.join(DEL, "FY2025年度业绩通稿数据核验报告.xlsx"))

# ============ 8. stats.json ============
stats = dict(
    tid=TID, asof=ASOF, cutoff=CUTOFF, press_date=PRESS_DATE,
    n_claims=N_CLAIMS, n_pass=len(PASS_IDS), n_fail=len(FAIL_IDS), n_unver=len(UNVER_IDS),
    pass_ids=PASS_IDS, fail_ids=FAIL_IDS, unver_ids=UNVER_IDS,
    rev_fy24=REV24, rev_fy25=REV25, yoy_rev=round(YOY_REV, 2),
    gmv_fy24=GMV24, gmv_fy25=GMV25, gmv_rev_ratio=round(GMV25 / REV25, 4),
    ord_fy24=ORD24, ord_fy25=ORD25, yoy_ord=round(YOY_ORD, 2),
    rev_q4_25=REV_Q4, ord_q4_25=ORD_Q4,
    fy24_pnl={k: FY24_PNL[k] for k in ("rev", "gm", "nm", "net")},
    fy25_pnl={k: FY25_PNL[k] for k in ("rev", "gm", "nm", "net")},
    q4_pnl={k: PNL["2025Q4"][k] for k in ("rev", "gm", "nm")},
    channels={ch: {k: (round(v, 4) if isinstance(v, float) else v)
                   for k, v in CH[ch].items()} for ch in CH_ORDER7},
    ops=dict(sku_total=SKU_TOTAL, sku_split=[SKU_GROWTH, SKU_MATURE, SKU_SEASON],
             first_buyers=FIRST_BUYERS_25, repurchase_buyers=REPURCHASE_25,
             repurchase_rate=round(REPURCHASE_RATE, 2),
             shipped_qty=SHIPPED_QTY_25, return_qty=RETURN_QTY_25,
             return_rate=round(RETURN_RATE_25, 2),
             nps_resp=NPS_RESP_25, nps_promo=NPS_PROMO_25, nps_detr=NPS_DETR_25,
             nps=round(NPS_25, 2), top_sku_share=TOP_SKU_SHARE),
    fx={k: FX[k] for k in ("USD/CNY", "EUR/CNY", "JPY/CNY", "MXN/CNY")},
    claims=[dict(id=c[0], loc=c[1], metric=c[2], claimed=c[3], period=c[6],
                 correct=eval_claim(c)[1], verdict=eval_claim(c)[2]) for c in CLAIMS],
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

# ============ 9. 自检输出 ============
print("claims:", N_CLAIMS, "pass:", len(PASS_IDS), "fail:", len(FAIL_IDS), "unver:", len(UNVER_IDS))
for c in CLAIMS:
    print(c[0], c[2][:18], "|材料值:", c[3], "|复算:", eval_claim(c)[1], "|", eval_claim(c)[2])
for p in sorted(os.listdir(ATT)) + sorted(os.listdir(DEL)):
    fp = os.path.join(ATT if p in os.listdir(ATT) else DEL, p)
    print(p, os.path.getsize(fp), "B")
