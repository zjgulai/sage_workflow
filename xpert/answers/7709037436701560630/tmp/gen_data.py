#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037436701560630 资本项目与投资者沟通工作流 > 编制投资者沟通材料（P1，meta_hit=true）
场景：棉朵BloomBaby FY2025 全年业绩投资者沟通材料数据底稿（报告期间 2025-01-01~2025-12-31）。
      分渠道收入结构与占比测算 / 毛利率与净利率季度趋势 / 费用率结构 / 经营现金流与自由现金流 /
      8项KPI目标达成率 / 期间·同比·数据状态标注规范 / 上期披露一致性与更正口径（CR-01~03）。
币种口径：USD 主口径；Amazon EU 为 EUR 结算渠道，附 EUR 原币并按 EUR/CNY=7.80 折 CNY 对照
      （EUR/USD≈1.0986 由 EUR/CNY 7.80 ÷ USD/CNY 7.10 推导）；USD/CNY=7.10 锚点。
与参考包 7705056565636681512（2025Q1-Q3 前三季度底稿）区隔：本题为 FY2025 全年口径，
      含经营现金流/自由现金流分季明细、KPI 目标达成率、FY2024 重述基数与三项更正记录。
与同 s3 姊妹题 T4（ESG 专项底稿）区隔：本题为经营业绩数据域。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, write_title

TID = "7709037436701560630"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 0. 全局常量 ============
PERIOD = "FY2025"
FY25_START, FY25_END = "2025-01-01", "2025-12-31"
ASOF = "2026-03-05"          # 底稿编制基准日（FY2025 年报披露准备期）
DISCLOSE_PLAN = "2026-03-20"  # 年度业绩披露计划日（口径说明用）

# 汇率锚点（BRAND_BIBLE 统一口径，2025-10 均值）
USD_CNY = Decimal("7.10")
EUR_CNY = Decimal("7.80")
EUR_USD_REF = (EUR_CNY / USD_CNY).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)  # 1.0986


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def i0(val):
    return int(Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def eur_to_cny(eur_val):
    return float((Decimal(str(eur_val)) * EUR_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def eur_to_usd(eur_val):
    return float((Decimal(str(eur_val)) * EUR_USD_REF).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def pct1(a, b):
    """同比/占比，返回小数（0.4234），展示时 ×100 保留1位小数；6位精度避免4位量化产生假边界（如215.25→215.2）"""
    return float((Decimal(str(a)) / Decimal(str(b))).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def fmt_pct(v):
    return f"{v * 100:.1f}%"


def kpi_fmt(v, unit):
    """KPI目标/实际值展示：usd→$千分位，pct→百分比，x→倍数，days→天数"""
    if unit == "usd":
        return f"${v:,.0f}"
    if unit == "pct":
        return f"{v * 100:.1f}%"
    if unit == "days":
        return f"{v:.0f}天"
    return f"{v:g}"


# ============ 1. 分渠道经营数据（附件01 源数据） ============
# (渠道, FY2025营收USD, FY2024营收USD重述, FY2025订单, FY2024订单, FY2025GMV, FY2024GMV,
#  FY2025 EUR原币|None, FY2024 EUR原币|None, 备注)
CHANNELS = [
    ("Amazon US", 12860000, 9640000, 148500, 118400, 14180000, 11150000, None, None,
     "第一大渠道；FBA美西/美东履约"),
    ("Amazon EU（DE/UK）", 8460000, 4980000, 103200, 62800, 9120000, 5580000,
     7701000, 4533000, "欧洲放量；EUR结算渠道（原币对照见表B）"),
    ("Shopify独立站", 3250000, 2260000, 41600, 30500, 3510000, 2560000, None, None,
     "美元/欧元双币种结算；复购率24.6%"),
    ("TikTok Shop US/UK", 3720000, 1180000, 57400, 18200, 4050000, 1420000, None, None,
     "达人直播+短视频；增速最快"),
    ("Mercado Libre墨西哥", 1310000, 720000, 16800, 10900, 1450000, 830000, None, None,
     "西语市场；MXN结算折USD"),
    ("线下门店及天猫/京东/私域", 730000, 620000, 9100, 7600, 810000, 690000, None, None,
     "SH-S01/CD-S01线下+天猫国际/京东国际+微信小程序私域+O2O"),
]
assert len(CHANNELS) == 6

# ============ 2. 分季度损益（附件02 源数据） ============
# (季度, FY2025营收, FY2024同期营收, 营业成本, 广告费, 履约费, 运营费用, 汇兑损益, 所得税)
QUARTERS = [
    ("2025Q1", 6990000, 4650000, 4160000, 1000000, 699000, 350000, 22000, 177000),
    ("2025Q2", 7430000, 4820000, 4420000, 1080000, 743000, 372000, -18000, 175000),
    ("2025Q3", 8160000, 5100000, 5020000, 1190000, 816000, 408000, -98000, 138000),
    ("2025Q4", 7750000, 4830000, 4680000, 1120000, 775000, 388000, 35000, 181000),
]
assert sum(q[1] for q in QUARTERS) == sum(c[1] for c in CHANNELS)          # FY2025营收两源一致
assert sum(q[2] for q in QUARTERS) == sum(c[2] for c in CHANNELS)          # FY2024营收两源一致

# 季度 GMV（Q3 为更正后口径，原披露 9,240,000 → 更正 8,980,000，见 CR-03）
Q_GMV = [("2025Q1", 7580000), ("2025Q2", 8140000), ("2025Q3", 8980000), ("2025Q4", 8420000)]
assert sum(g for _, g in Q_GMV) == sum(c[5] for c in CHANNELS)            # FY2025 GMV 两源一致

# ============ 3. 现金流（附件02 源数据，FY2025） ============
OCF_Q = [("2025Q1", 950000, "春节后回款高峰+Q1利润释放"),
         ("2025Q2", 910000, "欧洲站放量回款+应付账期周转"),
         ("2025Q3", 680000, "夏季促销铺货+欧洲VAT留抵占用"),
         ("2025Q4", 1180000, "年末回款高峰+Q4利润释放")]
CAPEX_FY25 = 1380000        # IT系统升级+德国仓自动化分拣投入
INV_CF_FY25 = -1380000      # 投资活动现金流净额=资本开支（本年无其他重大投资）
DIVIDEND = 240000           # FY2025 中期股利
LEASE_PRINCIPAL = 100000    # 租赁负债本金偿还
FIN_CF_FY25 = -(DIVIDEND + LEASE_PRINCIPAL)   # -340,000
CASH_BEGIN = 6240000        # 2025-01-01 现金及等价物

# ============ 4. 运营指标（附件02 源数据） ============
INV_END_BALANCE = 2808000   # 2025-12-31 期末存货余额 USD
INV_DAYS = i0(Decimal(str(INV_END_BALANCE)) / Decimal("4680000") * 90)   # 54天（近90天=Q4营业成本）
AD_ATTR_GMV = 16682000      # 广告归因GMV（平台归因口径）
REPAY_RATE = 0.246          # 独立站复购率 FY2025
NPS_SCORE = 61              # 净推荐值 FY2025

# FY2024 对照（重述后/已审计口径，详见附件04）
FY24 = {
    "rev": 19400000, "ni": 760000, "gm": 0.3800, "nm": 0.0392,
    "ad_ratio": 0.151, "ocf": 2150000, "inv_days": 49, "roas": 3.5,
    "repay": 0.218, "gmv": 22230000, "orders": 248400,
}
# FY2024 可由重述比率精确推导的报表值（单一来源）
FY24_GP = round(FY24["rev"] * FY24["gm"])        # 毛利 7,372,000
FY24_COGS = FY24["rev"] - FY24_GP                # 营业成本 12,028,000
FY24_AD = round(FY24["rev"] * FY24["ad_ratio"])  # 广告费 2,929,400

# ============ 5. FY2025 KPI 目标（附件04 源数据） ============
# (kpi_id, 指标, 目标值, 方向>=/<=, 单位usd/pct/x/days, 口径说明)
KPI_TARGETS = [
    ("KPI-01", "FY2025 营收（确认收入口径）", 28600000, ">=", "usd", "年度经营计划；扣退货折扣后确认收入"),
    ("KPI-02", "FY2025 毛利率", 0.385, ">=", "pct", "毛利/营收×100%"),
    ("KPI-03", "FY2025 净利率", 0.065, ">=", "pct", "净利润/营收×100%"),
    ("KPI-04", "FY2025 广告费率", 0.150, "<=", "pct", "广告费/营收×100%；上限管控"),
    ("KPI-05", "FY2025 经营活动现金流净额", 3200000, ">=", "usd", "间接法；年度现金流计划"),
    ("KPI-06", "广告归因 ROAS", 3.5, ">=", "x", "广告归因GMV/广告费；平台归因口径"),
    ("KPI-07", "独立站用户复购率", 0.200, ">=", "pct", "独立站BI；滚动12个月口径"),
    ("KPI-08", "存货周转天数", 60, "<=", "days", "期末存货/近90天营业成本×90；上限管控"),
]

# ============ 6. 更正记录（附件04 源数据，IR-05 判定基准） ============
# (cr_id, 涉及期间, 项目, 原披露值, 更正后值, 变动说明, 更正公告日, 事由, 本底稿采用口径)
CORRECTIONS = [
    ("CR-01", "FY2024全年", "营收/净利润/毛利率/广告费率",
     "营收$19,650,000、净利$780,000、毛利率38.4%、广告费率15.3%",
     "营收$19,400,000、净利$760,000、毛利率38.0%、广告费率15.1%",
     "营收-1.27%、净利-2.56%、毛利率-0.4pp、广告费率-0.2pp",
     "2025-04-18", "销售退货准备估计调整（Q4集中退货率上修）+平台返利重分类",
     "FY2025全部同比基数采用重述后$19,400,000；原披露值不再引用"),
    ("CR-02", "2025H1", "营收",
     "$14,520,000", "$14,420,000", "-$100,000（-0.69%）",
     "2025-09-15", "平台返利收入重分类至抵减项",
     "累计口径采用更正后$14,420,000（与Q1+Q2损益$14,420,000勾稽一致）"),
    ("CR-03", "2025Q3", "GMV",
     "$9,240,000", "$8,980,000", "-$260,000（-2.81%）",
     "2025-10-22", "TikTok Shop UK剔除未支付取消订单",
     "GMV季度序列采用更正后$8,980,000；FY2025 GMV合计$33,120,000"),
]

# ============ 7. 样式工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


def pct_fmt(v):
    return f"{v * 100:.1f}%"


# ============ 8. 渠道指标计算（自下而上） ============
CH = []
for name, r25, r24, o25, o24, g25, g24, e25, e24, note in CHANNELS:
    ch = {
        "name": name, "rev25": r25, "rev24": r24,
        "ord25": o25, "ord24": o24, "gmv25": g25, "gmv24": g24,
        "eur25": e25, "eur24": e24, "note": note,
        "rev_yoy": pct1(r25, r24) - 1.0,
        "ord_yoy": pct1(o25, o24) - 1.0,
        "gmv_yoy": pct1(g25, g24) - 1.0,
        "aov25": f2(r25 / o25),
        "aov24": f2(r24 / o24),
        "share25": pct1(r25, sum(c[1] for c in CHANNELS)),
    }
    CH.append(ch)

TOT = {
    "rev25": sum(c[1] for c in CHANNELS), "rev24": sum(c[2] for c in CHANNELS),
    "ord25": sum(c[3] for c in CHANNELS), "ord24": sum(c[4] for c in CHANNELS),
    "gmv25": sum(c[5] for c in CHANNELS), "gmv24": sum(c[6] for c in CHANNELS),
}
TOT["rev_yoy"] = pct1(TOT["rev25"], TOT["rev24"]) - 1.0
TOT["ord_yoy"] = pct1(TOT["ord25"], TOT["ord24"]) - 1.0
TOT["gmv_yoy"] = pct1(TOT["gmv25"], TOT["gmv24"]) - 1.0
TOT["aov25"] = f2(TOT["rev25"] / TOT["ord25"])
TOT["aov24"] = f2(TOT["rev24"] / TOT["ord24"])
TOT["share_sum"] = sum2(c["share25"] for c in CH)

# ============ 9. 季度损益计算 ============
QL = []
for q, rev, rev_py, cogs, ad, ful, ope, fx, tax in QUARTERS:
    gp = rev - cogs
    pbt = gp - ad - ful - ope + fx
    ni = pbt - tax
    QL.append({
        "q": q, "rev": rev, "rev_py": rev_py, "cogs": cogs, "gp": gp,
        "ad": ad, "ful": ful, "ope": ope, "fx": fx, "pbt": pbt, "tax": tax, "ni": ni,
        "rev_yoy": pct1(rev, rev_py) - 1.0,
        "gm": gp / rev, "nm": ni / rev, "ad_ratio": ad / rev,
        "ful_ratio": ful / rev, "ope_ratio": ope / rev,
    })

FY = {
    "rev": sum(q["rev"] for q in QL), "cogs": sum(q["cogs"] for q in QL),
    "gp": sum(q["gp"] for q in QL), "ad": sum(q["ad"] for q in QL),
    "ful": sum(q["ful"] for q in QL), "ope": sum(q["ope"] for q in QL),
    "fx": sum(q["fx"] for q in QL), "pbt": sum(q["pbt"] for q in QL),
    "tax": sum(q["tax"] for q in QL), "ni": sum(q["ni"] for q in QL),
}
FY["gm"] = FY["gp"] / FY["rev"]
FY["nm"] = FY["ni"] / FY["rev"]
FY["ad_ratio"] = FY["ad"] / FY["rev"]
FY["ful_ratio"] = FY["ful"] / FY["rev"]
FY["ope_ratio"] = FY["ope"] / FY["rev"]
FY["rev_yoy"] = pct1(FY["rev"], TOT["rev24"]) - 1.0   # 与渠道合计同源
assert FY["rev"] == TOT["rev25"] and FY["gp"] == 12050000 and FY["ni"] == 2379000

# ============ 10. 现金流与指标计算 ============
OCF_FY25 = sum(v for _, v, _ in OCF_Q)
FCF_FY25 = OCF_FY25 - CAPEX_FY25
CASH_END = CASH_BEGIN + OCF_FY25 + INV_CF_FY25 + FIN_CF_FY25
ROAS_FY25 = f2(AD_ATTR_GMV / FY["ad"] * 100) / 100   # 3.80

# ============ 11. KPI 达成率计算 ============
KPI_ACTUAL = {
    "KPI-01": FY["rev"], "KPI-02": FY["gm"], "KPI-03": FY["nm"],
    "KPI-04": FY["ad_ratio"], "KPI-05": OCF_FY25, "KPI-06": ROAS_FY25,
    "KPI-07": REPAY_RATE, "KPI-08": INV_DAYS,
}
KPI_RES = []
for kid, name, tgt, direction, unit, calib in KPI_TARGETS:
    act = KPI_ACTUAL[kid]
    ratio = act / tgt
    achieved = (ratio >= 1.0) if direction == ">=" else (ratio <= 1.0)
    KPI_RES.append({
        "kpi_id": kid, "name": name, "target": tgt, "direction": direction,
        "unit": unit, "calib": calib, "actual": act, "ratio": ratio,
        "achieved": achieved,
        "display": fmt_pct(act) if unit == "pct" else kpi_fmt(act, unit),
    })
N_ACHIEVE = sum(1 for k in KPI_RES if k["achieved"])
# 「超额」仅适用于下限型(≥)目标：上限型(≤)管控指标达标即计「达成」
N_BEAT = sum(1 for k in KPI_RES if k["direction"] == ">=" and k["ratio"] > 1.0)

# ============ 12. 写 5 份输入附件 ============
# --- 附件01：分渠道经营数据汇总 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby FY2025 分渠道经营数据汇总", 6)
r = put_note(ws1, 3, f"报告期间：{FY25_START} ~ {FY25_END}（FY2025 全年）；编制基准日 {ASOF}；年度业绩披露计划 {DISCLOSE_PLAN}。")
r = put_note(ws1, r, "口径：营收=扣退货、折扣与促销后的确认收入口径；GMV=买家支付金额口径（不扣退货）；占比=渠道营收/总营收；客单价=营收/订单数；同比=（本期-上年同期）/上年同期。")
r = put_note(ws1, r, f"FY2024 比较数据采用 2025-04-18 更正公告（CR-01）重述后口径（营收${TOT['rev24']:,}）；原披露值$19,650,000不再引用，详见附件04。")
r = put_note(ws1, r, "金额单位 USD（主口径）；Amazon EU 为 EUR 结算渠道，原币与 EUR/CNY=7.80 折 CNY 对照见「欧元区原币与汇率对照」表；USD/CNY=7.10 锚点（2025-10均值）。")
r = put_note(ws1, r, "数据状态：FY2025 全部经营数据为未经审计内部结账口径；对外引用前须财务总监确认（IR-03）。")

ws1_t = wb1.create_sheet("分渠道经营数据")
ch_rows = []
for c in CH:
    ch_rows.append([c["name"], c["rev25"], c["rev24"], pct_fmt(c["rev_yoy"] + 1.0) if False else f"{c['rev_yoy']*100:+.1f}%",
                    c["ord25"], c["ord24"], f"{c['ord_yoy']*100:+.1f}%",
                    c["gmv25"], c["gmv24"], f"{c['gmv_yoy']*100:+.1f}%",
                    pct_fmt(c["share25"]), f"{c['aov25']:,.2f}", c["note"]])
ch_rows.append(["合计", TOT["rev25"], TOT["rev24"], f"{TOT['rev_yoy']*100:+.1f}%",
                TOT["ord25"], TOT["ord24"], f"{TOT['ord_yoy']*100:+.1f}%",
                TOT["gmv25"], TOT["gmv24"], f"{TOT['gmv_yoy']*100:+.1f}%",
                "100.0%", f"{TOT['aov25']:,.2f}", "占比合计=100.0%"])
put_table(ws1_t, 1,
          ["渠道", "FY2025营收USD", "FY2024营收USD(重述)", "营收同比%", "FY2025订单数", "FY2024订单数",
           "订单同比%", "FY2025GMV_USD", "FY2024GMV_USD", "GMV同比%", "FY2025营收占比%", "客单价USD", "备注"],
          ch_rows,
          fmts={2: "#,##0", 3: "#,##0", 5: "#,##0", 6: "#,##0", 8: "#,##0", 9: "#,##0", 12: "#,##0.00"},
          widths=[26, 15, 17, 11, 12, 12, 11, 14, 14, 10, 13, 12, 42])

ws1_fx = wb1.create_sheet("欧元区原币与汇率对照")
write_title(ws1_fx, "EUR 结算渠道原币对照与 USD/CNY、EUR/CNY 折算（锚点：USD/CNY=7.10、EUR/CNY=7.80）", 8)
eur_rows = [
    ["Amazon EU（DE/UK）FY2025营收", 7701000, "EUR原币（结算币种）", f"{eur_to_usd(7701000):,.2f}", 8460000,
     f"{eur_to_usd(7701000)-8460000:+,.2f}", f"{eur_to_cny(7701000):,.2f}", "EUR→USD按EUR/USD≈1.0986折算，与USD列报尾差<0.01%"],
    ["Amazon EU（DE/UK）FY2024营收(重述)", 4533000, "EUR原币（结算币种）", f"{eur_to_usd(4533000):,.2f}", 4980000,
     f"{eur_to_usd(4533000)-4980000:+,.2f}", f"{eur_to_cny(4533000):,.2f}", "同上；FY2024采用CR-01重述后口径"],
    ["全渠道FY2025营收USD→CNY对照", TOT["rev25"], "USD/CNY=7.10", "—", TOT["rev25"], "—",
     f"{usd_to_cny(TOT['rev25']):,.2f}", "USD主口径CNY等值"],
    ["全渠道FY2024营收USD→CNY对照", TOT["rev24"], "USD/CNY=7.10", "—", TOT["rev24"], "—",
     f"{usd_to_cny(TOT['rev24']):,.2f}", "重述后基数CNY等值"],
]
put_table(ws1_fx, 3,
          ["项目", "原币金额", "折算口径", "折USD值(×1.0986)", "USD列报值", "尾差USD", "折CNY值", "备注"],
          eur_rows, fmts={2: "#,##0", 4: "#,##0.00", 5: "#,##0", 6: "#,##0.00", 7: "#,##0.00"},
          widths=[34, 14, 26, 16, 14, 12, 16, 52])
wb1.save(os.path.join(ATT, "附件01_分渠道经营数据汇总.xlsx"))

# --- 附件02：分季度损益与现金流数据 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 棉朵BloomBaby FY2025 分季度损益与现金流数据", 6)
r = put_note(ws2, 3, f"报告期间：{FY25_START} ~ {FY25_END}；编制基准日 {ASOF}。分季度损益为未经审计内部结账口径。")
r = put_note(ws2, r, "口径：毛利=营收-营业成本；毛利率=毛利/营收；广告费率=广告费/营收；净利率=净利润/营收；税前利润=毛利-广告费-履约费-运营费用+汇兑损益；净利润=税前利润-所得税（含海外子公司预提税，有效税率约22%）。")
r = put_note(ws2, r, "上年同期营收列为 FY2024 同季度重述后口径（CR-01），仅供同比；FY2024 完整年度数据见附件04。")

ws2_pnl = wb2.create_sheet("分季度损益")
pnl_rows = []
for q in QL:
    pnl_rows.append([q["q"], q["rev"], q["rev_py"], f"{q['rev_yoy']*100:+.1f}%", q["cogs"], q["gp"],
                     f"{q['gm']*100:.1f}%", q["ad"], f"{q['ad_ratio']*100:.1f}%",
                     q["ful"], f"{q['ful_ratio']*100:.1f}%", q["ope"], f"{q['ope_ratio']*100:.1f}%",
                     q["fx"], q["pbt"], q["tax"], q["ni"], f"{q['nm']*100:.1f}%"])
pnl_rows.append(["FY2025合计", FY["rev"], TOT["rev24"], f"{FY['rev_yoy']*100:+.1f}%", FY["cogs"], FY["gp"],
                 f"{FY['gm']*100:.1f}%", FY["ad"], f"{FY['ad_ratio']*100:.1f}%",
                 FY["ful"], f"{FY['ful_ratio']*100:.1f}%", FY["ope"], f"{FY['ope_ratio']*100:.1f}%",
                 FY["fx"], FY["pbt"], FY["tax"], FY["ni"], f"{FY['nm']*100:.1f}%"])
pnl_rows.append(["FY2024全年(重述)", FY24["rev"], "—", "—", FY24_COGS, FY24_GP, f"{FY24['gm']*100:.1f}%",
                 FY24_AD, f"{FY24['ad_ratio']*100:.1f}%", "—", "—", "—",
                 "—", "—", "—", FY24["ni"], f"{FY24['nm']*100:.1f}%"])
put_table(ws2_pnl, 1,
          ["季度", "营收USD", "上年同期营收USD", "营收同比%", "营业成本USD", "毛利USD", "毛利率%",
           "广告费USD", "广告费率%", "履约费USD", "履约费率%", "运营费用USD", "运营费用率%",
           "汇兑损益USD", "税前利润USD", "所得税USD", "净利润USD", "净利率%"],
          pnl_rows,
          fmts={2: "#,##0", 3: "#,##0", 5: "#,##0", 6: "#,##0", 8: "#,##0", 10: "#,##0", 12: "#,##0",
                14: "#,##0", 15: "#,##0", 16: "#,##0", 17: "#,##0"},
          widths=[16, 13, 15, 10, 13, 12, 9, 12, 10, 12, 10, 12, 10, 12, 13, 12, 12, 9])

ws2_cf = wb2.create_sheet("现金流与运营指标")
write_title(ws2_cf, "FY2025 现金流分季、年度现金流与运营指标（USD）", 5)
r = put_note(ws2_cf, 2, "口径：经营活动现金流净额=间接法（净利润+折旧摊销-营运资金变动+汇兑调整）；自由现金流=经营现金流净额-资本开支；存货周转天数=期末存货余额/近90天营业成本×90。")

ws2_cf.cell(row=4, column=1, value="分季度经营活动现金流净额").font = SECT_FONT
ocf_rows = [[q, v, note] for q, v, note in OCF_Q]
ocf_rows.append(["FY2025合计", OCF_FY25, "四个季度加总"])
put_table(ws2_cf, 5, ["季度", "经营活动现金流净额USD", "变动说明"], ocf_rows,
          fmts={2: "#,##0"}, widths=[12, 22, 52])

r2 = 5 + len(ocf_rows) + 2
ws2_cf.cell(row=r2, column=1, value="年度现金流与运营指标").font = SECT_FONT
cf_rows = [
    ["经营活动现金流净额（FY2025全年）", OCF_FY25, "USD", "间接法", "未经审计", "FY2024: $2,150,000（已审计）"],
    ["资本开支（购建长期资产）", CAPEX_FY25, "USD", "IT系统升级+德国仓自动化分拣", "未经审计", "FY2024: $980,000"],
    ["投资活动现金流净额", INV_CF_FY25, "USD", "=资本开支（本年无其他重大投资）", "未经审计", "—"],
    ["筹资活动现金流净额", FIN_CF_FY25, "USD", f"中期股利${DIVIDEND:,}+租赁负债本金${LEASE_PRINCIPAL:,}", "未经审计", "—"],
    ["自由现金流（OCF-资本开支）", FCF_FY25, "USD", "=经营净额-资本开支", "未经审计", "FY2024: $1,170,000"],
    ["期初现金及等价物（2025-01-01）", CASH_BEGIN, "USD", "2024年末余额", "已审计", "—"],
    ["期末现金及等价物（2025-12-31）", CASH_END, "USD", "=期初+经营+投资+筹资", "未经审计", "—"],
    ["存货周转天数（2025-12-31）", INV_DAYS, "天", f"期末存货${INV_END_BALANCE:,}/近90天营业成本$4,680,000×90", "ERP口径", "FY2024末: 49天"],
    ["广告归因GMV（FY2025全年）", AD_ATTR_GMV, "USD", "平台归因口径，非全链路", "未经审计", "FY2024: $12,540,000"],
    ["广告归因ROAS（FY2025全年）", f"{ROAS_FY25:.2f}", "倍", "广告归因GMV/广告费", "平台归因口径", "FY2024: 3.5"],
    ["独立站用户复购率（FY2025）", f"{REPAY_RATE*100:.1f}", "%", "独立站BI；滚动12个月", "未经审计", "FY2024: 21.8%"],
    ["净推荐值NPS（FY2025）", NPS_SCORE, "分", "-100~+100；全渠道客户调研", "未经审计", "FY2024: 57"],
    ["汇率锚点 USD/CNY", "7.10", "—", "2025-10均值", "锚点", "—"],
    ["汇率锚点 EUR/CNY", "7.80", "—", "2025-10均值", "锚点", "—"],
    ["推导汇率 EUR/USD", f"{float(EUR_USD_REF):.4f}", "—", "=EUR/CNY÷USD/CNY=7.80÷7.10", "推导", "—"],
]
put_table(ws2_cf, r2 + 1, ["指标", "数值", "单位", "口径说明", "数据状态", "上年对照"], cf_rows,
          fmts={2: "#,##0.00"}, widths=[34, 14, 8, 46, 12, 26])
wb2.save(os.path.join(ATT, "附件02_分季度损益与现金流数据.xlsx"))

# --- 附件03：投资者材料模板与规范 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "材料规范"
write_title(ws3, "附件03 · 投资者沟通材料模板与规范 IR-01~09", 4)
r = put_note(ws3, 2, "说明：①本规范适用于年度业绩通稿、业绩说明会材料、投资者Q&A备查等对外投资者沟通材料的数据底稿编制；②底稿是对外材料的统一数据基准，缺部分即不完整；③全部规则编号 IR-01~IR-09 为唯一权威口径。")

RULES = [
    ("IR-01", "材料结构", "投资者沟通材料数据底稿必须包含七个部分：核心KPI摘要/分渠道收入结构/盈利能力趋势/费用率与现金流结构/增长战略与风险指标/Q&A数据备查/口径与更正说明", "缺部分即不完整"),
    ("IR-02", "KPI口径", "GMV=买家支付金额；营收=扣退货折扣后确认收入口径；毛利率=毛利/营收；净利率=净利润/营收；客单价=营收/订单数；渠道占比=渠道营收/总营收；口径定义详见附件05", "口径定义详见附件05"),
    ("IR-03", "期间与状态标注", "所有KPI须标注期间（FY2025全年/单季/累计口径）与数据状态（未经审计=内部结账口径/已审计/已更正）；未经审计数据对外引用前须财务总监确认", "期间+状态双标注"),
    ("IR-04", "同比标注", "增长率须标注分母为上年同期并给出计算式（本期/上年同期-1）；FY2025同比基数一律采用FY2024重述后口径$19,400,000（CR-01）", "同比基数=FY2024重述后"),
    ("IR-05", "一致性与更正处理", "与附件04上期已披露数据冲突时，以最近一期更正后口径为准并在口径说明中注明更正编号（CR-01~CR-03）；原披露值不得引用", "更正记录见附件04"),
    ("IR-06", "汇率与币种口径", "金额以USD为主口径列报；Amazon EU为EUR结算渠道须附EUR原币并按EUR/CNY=7.80折CNY对照；USD/CNY=7.10、EUR/CNY=7.80为2025-10均值锚点；EUR→USD按≈1.0986（=7.80÷7.10推导）", "锚点汇率固定"),
    ("IR-07", "KPI达成率口径", "达成率=实际值/目标值；下限型目标（≥）达成率≥100%判定达成、上限型目标（≤）达成率≤100%判定达成；比率型KPI以百分点（pp）表述变动", "8项KPI目标见附件04"),
    ("IR-08", "现金流口径", "经营活动现金流净额=间接法；自由现金流=经营现金流净额-资本开支；存货周转天数=期末存货余额/近90天营业成本×90；ROAS=广告归因GMV/广告费（平台归因口径）", "口径定义详见附件05"),
    ("IR-09", "风险指标与免责声明", "须包含四类风险的量化指标：汇率波动/平台政策/库存与物流/监管合规；含预测性内容须附安全港声明，历史业绩不代表未来表现", "预测内容单独标注"),
]
put_table(ws3, 4, ["规则编号", "规则名称", "口径与公式全文", "说明/适用范围"], RULES,
          widths=[10, 20, 110, 24])
wb3.save(os.path.join(ATT, "附件03_投资者材料模板与规范.xlsx"))

# --- 附件04：上期披露数据、更正记录与FY2025 KPI目标 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "上期已披露数据"
write_title(ws4, "附件04-A · 上期投资者材料已披露数据与更正后口径（本底稿采用基准）", 5)
r = put_note(ws4, 2, "口径说明：①本表为上期已对外披露口径及更正后口径；②冲突时以最近一期更正后口径为准（IR-05）；③「本底稿采用」列为 FY2025 底稿唯一引用口径。")
prior_rows = [
    ["2024财年营收（原披露）", 19650000, "USD", "已审计→已更正", "CR-01重述，不引用"],
    ["2024财年营收（重述后·本底稿采用）", TOT["rev24"], "USD", "已审计(重述)", "FY2025同比基数"],
    ["2024财年净利润（原披露）", 780000, "USD", "已审计→已更正", "CR-01重述，不引用"],
    ["2024财年净利润（重述后·本底稿采用）", FY24["ni"], "USD", "已审计(重述)", "净利率3.9%"],
    ["2024财年毛利率（重述后）", f"{FY24['gm']*100:.1f}", "%", "已审计(重述)", "原披露38.4%"],
    ["2024财年广告费率（重述后）", f"{FY24['ad_ratio']*100:.1f}", "%", "已审计(重述)", "原披露15.3%"],
    ["2024财年毛利（重述后·推导）", FY24_GP, "USD", "已审计(重述)", "=营收$19,400,000×毛利率38.0%"],
    ["2024财年营业成本（重述后·推导）", FY24_COGS, "USD", "已审计(重述)", "=营收-毛利"],
    ["2024财年广告费（重述后·推导）", FY24_AD, "USD", "已审计(重述)", "=营收×广告费率15.1%"],
    ["2024财年经营现金流净额", FY24["ocf"], "USD", "已审计", "间接法"],
    ["2024财年存货周转天数（年末）", FY24["inv_days"], "天", "已审计", "ERP口径"],
    ["2024财年广告归因ROAS", FY24["roas"], "倍", "已审计", "平台归因口径"],
    ["2024财年独立站复购率", f"{FY24['repay']*100:.1f}", "%", "已审计", "独立站BI"],
    ["2024财年GMV", FY24["gmv"], "USD", "已审计(重述)", "买家支付金额口径"],
    ["2024财年订单数", FY24["orders"], "单", "已审计(重述)", "—"],
    ["2025H1营收（投资者通稿原披露）", 14520000, "USD", "已披露→已更正", "CR-02重述，不引用"],
    ["2025H1营收（更正后·本底稿采用）", 14420000, "USD", "已更正", "=Q1+Q2损益14,420,000勾稽一致"],
    ["2025Q3 GMV（业绩通稿原披露）", 9240000, "USD", "已披露→已更正", "CR-03重述，不引用"],
    ["2025Q3 GMV（更正后·本底稿采用）", 8980000, "USD", "已更正", "FY2025 GMV序列采用更正后"],
]
put_table(ws4, 4, ["项目", "数值", "单位", "数据状态", "备注"], prior_rows,
          fmts={2: "#,##0"}, widths=[44, 14, 8, 16, 44])

ws4_cr = wb4.create_sheet("更正记录CR-01~03")
write_title(ws4_cr, "更正记录明细（IR-05 判定基准：冲突时以最近一期更正后口径为准）", 9)
cr_rows = [list(c) for c in CORRECTIONS]
put_table(ws4_cr, 3,
          ["更正编号", "涉及期间", "项目", "原披露值", "更正后值", "变动额/幅度", "更正公告日", "事由", "本底稿采用口径"],
          cr_rows, widths=[10, 12, 30, 40, 40, 26, 12, 44, 52])

ws4_kpi = wb4.create_sheet("FY2025_KPI目标")
write_title(ws4_kpi, "FY2025 年度 KPI 目标（2025-12 年度经营计划批准口径）", 5)
kpi_rows = [[kid, name, kpi_fmt(tgt, unit), direction, calib] for kid, name, tgt, direction, unit, calib in KPI_TARGETS]
put_table(ws4_kpi, 3, ["KPI编号", "指标", "FY2025目标", "方向", "口径说明"], kpi_rows,
          widths=[10, 40, 14, 8, 56])
wb4.save(os.path.join(ATT, "附件04_上期披露数据更正记录与KPI目标.xlsx"))

# --- 附件05：KPI口径定义表 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "KPI口径定义"
write_title(ws5, "附件05 · FY2025 KPI 口径定义表（全部指标唯一权威口径）", 4)
KPI_DEFS = [
    ("GMV", "买家支付金额（含税前成交额，不扣退货）；FY2025合计采用更正后口径（CR-03）", "渠道经营报表", "FY2025全年"),
    ("营收", "扣退货、折扣与促销后的确认收入口径；与GMV严格区分", "财务部结账", "FY2025全年"),
    ("毛利", "营收-营业成本（采购成本+头程+平台仓储履约分摊）", "财务部结账", "分季/FY"),
    ("毛利率", "毛利/营收×100%", "计算值", "分季/FY"),
    ("净利润", "税前利润-所得税（含海外子公司预提税，有效税率约22%）", "财务部结账", "分季/FY"),
    ("净利率", "净利润/营收×100%", "计算值", "分季/FY"),
    ("广告费", "Amazon/Google/TikTok广告消耗合计", "广告平台导出", "分季/FY"),
    ("广告费率", "广告费/营收×100%", "计算值", "分季/FY"),
    ("ROAS", "广告归因GMV/广告费（平台归因口径，非全链路归因）", "广告平台导出", "FY2025全年"),
    ("客单价", "营收/订单数（USD）", "计算值", "FY2025全年"),
    ("渠道占比", "渠道营收/总营收×100%；六渠道合计=100%", "计算值", "FY2025全年"),
    ("同比增速", "（本期-上年同期）/上年同期×100%；基数=FY2024重述后口径（CR-01）", "计算值", "分季/FY"),
    ("KPI达成率", "实际值/目标值；≥型目标达成率≥100%判达成，≤型目标达成率≤100%判达成", "计算值", "FY2025全年"),
    ("经营活动现金流净额", "间接法：净利润+折旧摊销-营运资金变动+汇兑调整", "财务部现金流量表", "分季/FY"),
    ("自由现金流", "经营活动现金流净额-资本开支", "计算值", "FY2025全年"),
    ("存货周转天数", "期末存货余额/近90天营业成本×90（ERP库存快照口径）", "ERP", "期末时点"),
    ("复购率", "独立站滚动12个月复购用户占比（独立站BI）", "独立站BI", "FY2025全年"),
    ("数据状态", "未经审计=内部结账口径；已审计=年报审计口径；已更正=更正公告后口径", "—", "全局"),
]
put_table(ws5, 3, ["指标", "定义", "数据来源", "期间口径"], KPI_DEFS, widths=[18, 78, 20, 14])
wb5.save(os.path.join(ATT, "附件05_KPI口径定义表.xlsx"))


# ============ 13. 写交付物：FY2025年度业绩投资者沟通材料数据底稿.xlsx（7 Sheets） ============
wb_del = openpyxl.Workbook()

# ---------- Sheet 1: 核心KPI摘要 ----------
ws = wb_del.active
ws.title = "核心KPI摘要"
write_title(ws, f"棉朵BloomBaby FY2025年度业绩投资者沟通材料数据底稿 · 核心KPI摘要（{FY25_START}~{FY25_END}，编制基准{ASOF}）", 10)
put_note(ws, 2, "口径：USD主口径；全部FY2025经营数据为未经审计内部结账口径；同比基数=FY2024重述后$19,400,000（CR-01）；KPI达成率=实际/目标（IR-07）。")

ws.cell(row=4, column=1, value="一、核心经营指标（达成率=实际/目标，IR-07）").font = SECT_FONT
# 列：A指标 B FY2025实际 C FY2024(重述) D 同比/变动 E KPI目标 F 达成率 G 达成判定 H 期间 I 数据状态 J 口径说明
# 数据行自第6行起（put_table start_row=5 → 表头5、数据6~17）
_kpi_r = [5]  # 可变计数器：当前数据行=6起
def kpi_row(name, act, prev, kind, target_txt, target_num, direction, period, status, calib):
    _kpi_r[0] += 1
    r = _kpi_r[0]
    if kind == "days":
        d_f = f"=B{r}-C{r}"
    else:
        d_f = f"=(B{r}-C{r})/C{r}" if kind in ("amt", "plain") else f"=(B{r}-C{r})*100"
    if target_num is None:
        f_f, g_f = "—", "—"
    else:
        f_f = f"=B{r}/{target_num}"
        g_f = f'=IF(F{r}{">=" if direction == ">=" else "<="}1,"达成","未达成")'
    return [name, act, prev, d_f, target_txt, f_f, g_f, period, status, calib]


kpi_sum_rows = [
    kpi_row("营收（确认收入口径）", TOT["rev25"], TOT["rev24"], "amt", "≥$28,600,000", 28600000, ">=",
            "FY2025全年", "未经审计", "扣退货折扣后确认收入；KPI-01"),
    kpi_row("GMV（买家支付金额）", TOT["gmv25"], FY24["gmv"], "amt", "—", None, None,
            "FY2025全年", "未经审计", "含税前成交额不扣退货；CR-03更正后"),
    kpi_row("订单量（单）", TOT["ord25"], TOT["ord24"], "amt", "—", None, None,
            "FY2025全年", "未经审计", "全渠道合计"),
    kpi_row("客单价（USD）", TOT["aov25"], TOT["aov24"], "plain", "—", None, None,
            "FY2025全年", "未经审计", "=营收/订单数"),
    kpi_row("毛利率", FY["gm"], FY24["gm"], "ratio", "≥38.5%", 0.385, ">=",
            "FY2025全年", "未经审计", "毛利/营收；KPI-02；FY2024重述38.0%"),
    kpi_row("净利率", FY["nm"], FY24["nm"], "ratio", "≥6.5%", 0.065, ">=",
            "FY2025全年", "未经审计", "净利/营收；KPI-03；FY2024重述3.9%"),
    kpi_row("广告费率", FY["ad_ratio"], FY24["ad_ratio"], "ratio", "≤15.0%", 0.15, "<=",
            "FY2025全年", "未经审计", "广告费/营收；上限管控；KPI-04"),
    kpi_row("经营活动现金流净额", OCF_FY25, FY24["ocf"], "amt", "≥$3,200,000", 3200000, ">=",
            "FY2025全年", "未经审计", "间接法；KPI-05"),
    kpi_row("自由现金流（OCF-资本开支）", FCF_FY25, 1170000, "amt", "—", None, None,
            "FY2025全年", "未经审计", "资本开支$1,380,000"),
    kpi_row("广告归因ROAS", ROAS_FY25, FY24["roas"], "plain", "≥3.5", 3.5, ">=",
            "FY2025全年", "未经审计", "平台归因口径；KPI-06"),
    kpi_row("独立站复购率", REPAY_RATE, FY24["repay"], "ratio", "≥20.0%", 0.20, ">=",
            "FY2025全年", "未经审计", "独立站BI；KPI-07"),
    kpi_row("存货周转天数", INV_DAYS, FY24["inv_days"], "days", "≤60天", 60, "<=",
            "2025-12-31", "ERP口径", "期末存货$2,808,000/近90天成本×90；KPI-08"),
]

end1 = put_table(ws, 5,
                 ["指标", "FY2025实际", "FY2024(重述)", "同比/变动", "KPI目标", "达成率", "达成判定",
                  "期间", "数据状态", "口径说明"],
                 kpi_sum_rows,
                 widths=[24, 14, 14, 12, 14, 10, 10, 14, 10, 46])
# 分单元格数字格式（B实际/C对比/D变动/F达成率）
_cell_fmt = {
    0: ("#,##0", "#,##0", "0.0%", "0.0%"),   # 营收
    1: ("#,##0", "#,##0", "0.0%", "—"),       # GMV
    2: ("#,##0", "#,##0", "0.0%", "—"),       # 订单
    3: ("#,##0.00", "#,##0.00", "0.0%", "0.0%"),  # 客单价(无目标列F为—文本，不设格式)
    4: ("0.0%", "0.0%", "0.0\"pp\"", "0.0%"),  # 毛利率
    5: ("0.0%", "0.0%", "0.0\"pp\"", "0.0%"),  # 净利率
    6: ("0.0%", "0.0%", "0.0\"pp\"", "0.0%"),  # 广告费率
    7: ("#,##0", "#,##0", "0.0%", "0.0%"),   # OCF
    8: ("#,##0", "#,##0", "0.0%", "—"),       # FCF
    9: ("0.00", "0.00", "0.0%", "0.0%"),       # ROAS
    10: ("0.0%", "0.0%", "0.0\"pp\"", "0.0%"), # 复购率
    11: ("#,##0", "#,##0", "#,##0", "0.0%"), # 存货周转天数
}
for i, fmts in _cell_fmt.items():
    rr = 6 + i
    ws.cell(row=rr, column=2).number_format = fmts[0]
    ws.cell(row=rr, column=3).number_format = fmts[1]
    ws.cell(row=rr, column=4).number_format = fmts[2]
    if fmts[3] != "—":
        ws.cell(row=rr, column=6).number_format = fmts[3]

# KPI达成率总览小节
r = end1 + 2
ws.cell(row=r, column=1, value="二、FY2025 KPI 达成率总览（8项年度KPI目标，附件04）").font = SECT_FONT
kpi_rows = []
for k in KPI_RES:
    tgt_disp = kpi_fmt(k["target"], k["unit"])
    act_disp = kpi_fmt(k["actual"], k["unit"])
    kpi_rows.append([k["kpi_id"], k["name"], tgt_disp, k["direction"], act_disp,
                     f"{k['ratio']*100:.1f}%",
                     "达成（超额）" if (k["direction"] == ">=" and k["ratio"] > 1.0) else ("达成" if k["achieved"] else "未达成"),
                     k["calib"]])
kpi_rows.append(["合计", f"{N_ACHIEVE}/8 项达成（其中 {N_BEAT} 项超额）", "—", "—", "—", "—", "—", "IR-07"])
put_table(ws, r + 1,
          ["KPI编号", "指标", "FY2025目标", "方向", "FY2025实际", "达成率", "判定", "口径说明"],
          kpi_rows, widths=[10, 38, 14, 8, 14, 10, 14, 50])

# ---------- Sheet 2: 分渠道收入结构 ----------
ws2 = wb_del.create_sheet("分渠道收入结构")
write_title(ws2, "FY2025 分渠道收入结构与占比测算（USD主口径；占比=渠道营收/总营收$30,330,000）", 9)
ch_del_rows = []
for idx, c in enumerate(CH):
    excel_row = 5 + idx  # put_table(start_row=4)：表头4、数据5~10、合计11
    ch_del_rows.append([c["name"], c["rev25"], c["rev24"], f"=(B{excel_row}-C{excel_row})/C{excel_row}",
                        c["ord25"], c["gmv25"], f"=B{excel_row}/$B$11", f"=B{excel_row}/E{excel_row}",
                        c["aov25"], c["note"]])
ch_del_rows.append(["合计", "=SUM(B5:B10)", "=SUM(C5:C10)", "=(B11-C11)/C11",
                    "=SUM(E5:E10)", "=SUM(G5:G10)", "=SUM(H5:H10)", "=B11/E11", "占比合计=100.0%"])
put_table(ws2, 4,
          ["渠道", "FY2025营收USD", "FY2024营收USD(重述)", "营收同比", "FY2025订单数", "FY2025GMV_USD",
           "FY2025营收占比", "客单价USD(营收/订单)", "备注"],
          ch_del_rows,
          fmts={2: "#,##0", 3: "#,##0", 4: "0.0%", 5: "#,##0", 6: "#,##0", 7: "0.0%", 8: "#,##0.00"},
          widths=[26, 15, 17, 11, 13, 14, 13, 16, 44])

r = 14
ws2.cell(row=r, column=1, value="EUR 结算渠道原币与汇率对照（Amazon EU；EUR/CNY=7.80、USD/CNY=7.10、EUR/USD≈1.0986）").font = SECT_FONT
eur_del_rows = [
    ["Amazon EU FY2025营收", "€7,701,000", f"{eur_to_usd(7701000):,.2f}", 8460000, f"{eur_to_usd(7701000)-8460000:+,.2f}", f"{eur_to_cny(7701000):,.2f}", "EUR原币为结算币种原值；折USD尾差<0.01%"],
    ["Amazon EU FY2024营收(重述)", "€4,533,000", f"{eur_to_usd(4533000):,.2f}", 4980000, f"{eur_to_usd(4533000)-4980000:+,.2f}", f"{eur_to_cny(4533000):,.2f}", "CR-01重述后口径"],
    ["全渠道FY2025营收USD→CNY", f"${TOT['rev25']:,}", "—", TOT["rev25"], "—", f"{usd_to_cny(TOT['rev25']):,.2f}", "USD/CNY=7.10 CNY等值"],
    ["全渠道FY2024营收USD→CNY", f"${TOT['rev24']:,}", "—", TOT["rev24"], "—", f"{usd_to_cny(TOT['rev24']):,.2f}", "重述后基数CNY等值"],
]
put_table(ws2, r + 1,
          ["项目", "原币金额", "折USD值(×1.0986)", "USD列报值", "尾差USD", "折CNY值", "备注"],
          eur_del_rows, fmts={3: "#,##0.00", 4: "#,##0", 5: "#,##0.00", 6: "#,##0.00"},
          widths=[30, 14, 16, 14, 12, 16, 52])

# ---------- Sheet 3: 盈利能力趋势 ----------
ws3 = wb_del.create_sheet("盈利能力趋势")
write_title(ws3, "FY2025 盈利能力季度趋势（毛利率/净利率；Q3 受大件占比提升+夏季促销折扣+汇兑损失拖累）", 8)
tr_rows = []
for idx, q in enumerate(QL):
    rr = 4 + idx  # put_table(start_row=3)：表头3、数据4~9
    tr_rows.append([q["q"], q["rev"], f"{q['rev_yoy']*100:+.1f}%",
                    q["gp"], f"=D{rr}/B{rr}", q["ni"], f"=F{rr}/B{rr}", ""])
tr_rows.append(["FY2025合计", FY["rev"], f"{FY['rev_yoy']*100:+.1f}%", FY["gp"], "=D8/B8", FY["ni"], "=F8/B8", "Q1-Q4加总"])
tr_rows.append(["FY2024全年(重述)", FY24["rev"], "—", FY24_GP, FY24["gm"], FY24["ni"], FY24["nm"], "已审计(重述)；CR-01"])
put_table(ws3, 3,
          ["期间", "营收USD", "营收同比", "毛利USD", "毛利率", "净利润USD", "净利率", "趋势备注"],
          tr_rows, fmts={2: "#,##0", 4: "#,##0", 5: "0.0%", 6: "#,##0", 7: "0.0%"},
          widths=[16, 13, 11, 12, 9, 12, 9, 60])
# 备注列
trend_notes = ["年货节+开学季备货；毛利率高位", "618大促+欧洲放量；毛利率持平",
               "夏季促销折扣+大件占比提升+汇兑损失$98K→毛利率/净利率双降",
               "双11/黑五/圣诞大促收官；毛利率回升", "全年加权", "已审计(重述)"]
for i, n in enumerate(trend_notes):
    ws3.cell(row=4 + i, column=8, value=n)

r = 12
ws3.cell(row=r, column=1, value="归因说明（IR-01/IR-09）").font = SECT_FONT
attr_rows = [
    ["Q3毛利率降至38.5%（Q1 40.5%/Q2 40.5%/Q4 39.6%）", "大件母婴品（婴儿车/安全座椅）占比提升摊薄毛利 + 夏季促销折扣力度加大；Q4随折扣收敛回升至39.6%"],
    ["Q3净利率降至6.0%（Q1 9.0%/Q2 8.4%/Q4 8.3%）", "毛利率下滑+单季汇兑损失$98,000（EUR/MXN波动）双重拖累；Q4汇兑转正$35,000"],
    ["FY2025全年毛利率39.7%、净利率7.8%", "较FY2024重述口径（38.0%/3.9%）分别+1.7pp/+3.9pp；规模效应+费率管控见Sheet4"],
]
put_table(ws3, r + 1, ["观察点", "归因与数据支撑"], attr_rows, widths=[52, 100])

# ---------- Sheet 4: 费用率与现金流结构 ----------
ws4d = wb_del.create_sheet("费用率与现金流结构")
write_title(ws4d, "FY2025 费用率结构与经营现金流（USD；费率=费用/营收）", 8)
exp_rows = []
for idx, q in enumerate(QL):
    rr = 4 + idx  # put_table(start_row=3)：表头3、数据4~9
    exp_rows.append([q["q"], q["rev"], q["ad"], f"=C{rr}/B{rr}", q["ful"], f"=E{rr}/B{rr}",
                     q["ope"], f"=G{rr}/B{rr}", q["fx"]])
exp_rows.append(["FY2025合计", FY["rev"], FY["ad"], "=C8/B8", FY["ful"], "=E8/B8", FY["ope"], "=G8/B8", FY["fx"]])
exp_rows.append(["FY2024全年(重述)", FY24["rev"], FY24_AD, FY24["ad_ratio"], "—", "—",
                 "—", "—", "—"])
put_table(ws4d, 3,
          ["期间", "营收USD", "广告费USD", "广告费率", "履约费USD", "履约费率", "运营费用USD", "运营费用率", "汇兑损益USD"],
          exp_rows, fmts={2: "#,##0", 3: "#,##0", 4: "0.0%", 5: "#,##0", 6: "0.0%", 7: "#,##0", 8: "0.0%", 9: "#,##0"},
          widths=[16, 13, 12, 10, 12, 10, 12, 10, 13])

r = 12
ws4d.cell(row=r, column=1, value="经营现金流与自由现金流（分季+全年）").font = SECT_FONT
cf_del_rows = []
for idx, (q, v, note) in enumerate(OCF_Q):
    cf_del_rows.append([q, v, note])
cf_del_rows.append(["FY2025合计", f"=SUM(B{r+2}:B{r+5})", "经营活动现金流净额"])
cf_del_rows.append(["资本开支", CAPEX_FY25, "IT系统升级+德国仓自动化分拣"])
cf_del_rows.append(["自由现金流", f"=B{r+6}-B{r+7}", "=经营净额-资本开支"])
cf_del_rows.append(["期末现金及等价物", CASH_END, "期初$6,240,000+经营$3,720,000-投资$1,380,000-筹资$0.34M"])
put_table(ws4d, r + 1, ["项目", "金额USD", "说明"], cf_del_rows,
          fmts={2: "#,##0"}, widths=[26, 14, 70])

# ---------- Sheet 5: 增长战略与风险指标 ----------
ws5d = wb_del.create_sheet("增长战略与风险指标")
write_title(ws5d, "FY2025 增长战略支撑与四类风险量化指标（IR-09）", 5)
ws5d.cell(row=3, column=1, value="增长战略支撑（数据可由Sheet2复核）").font = SECT_FONT
g_rows = [
    ["TikTok Shop US/UK 扩张", "FY2025营收$3,720,000、YoY+215.3%、占比12.3%——增速最快渠道", "占比仍小基数，达人矩阵与直播排班持续投入"],
    ["欧洲站放量（Amazon EU）", "FY2025营收$8,460,000、YoY+69.9%、占比27.9%；EUR结算原币€7,701,000", "DE/UK双站放量；EUR/CNY=7.80对照见Sheet2"],
    ["独立站高复购", "FY2025营收$3,250,000、YoY+43.8%；复购率24.6%（FY2024:21.8%）", "私域会员与订阅制渗透提升"],
    ["Mercado Libre 墨西哥", "FY2025营收$1,310,000、YoY+81.9%、占比4.3%", "西语市场NOM/RFC合规持续投入"],
    ["线下+天猫/京东/私域", "FY2025营收$730,000、YoY+17.7%、占比2.4%", "SH-S01/CD-S01体验店+跨境入仓+微信小程序"],
]
put_table(ws5d, 4, ["增长方向", "FY2025量化支撑", "备注"], g_rows, widths=[30, 62, 44])

r = 11
ws5d.cell(row=r, column=1, value="四类风险量化指标（IR-09）").font = SECT_FONT
risk_rows = [
    ["汇率波动", "FY2025汇兑损益-59,000（Q3单季-98,000为主因，EUR/MXN波动；Q1+22,000/Q4+35,000对冲）", "锚点USD/CNY=7.10、EUR/CNY=7.80；Amazon EU占比27.9%带来EUR敞口", "监控月度汇率敞口与自然对冲比例"],
    ["平台政策", "广告费率14.5%（目标≤15.0%）、ROAS 3.80（目标≥3.5）；TikTok占比12.3%快速上升", "平台佣金/仓储费率政策变动；广告归因口径非全链路", "费率月度看板+多平台分散"],
    ["库存物流", "存货周转54天（FY2024末49天）；期末存货$2,808,000；Q3铺货+欧洲仓备货", "大件婴儿车/安全座椅长尾库龄风险", "库龄分布监控+呆滞预警"],
    ["监管合规", "二类备案有效期至2027-03-31；ISO 9001有效；墨西哥VAT自查2025-10完成；欧盟EPR包装登记2025-09完成", "跨境品类合规与数据出境（GDPR）", "合规日历季度复核"],
]
put_table(ws5d, r + 1, ["风险类别", "FY2025量化指标", "风险敞口说明", "应对/监控"], risk_rows, widths=[14, 66, 50, 36])

# ---------- Sheet 6: Q&A数据备查 ----------
ws6 = wb_del.create_sheet("Q&A数据备查")
write_title(ws6, "投资者Q&A数据备查（答案均引用本底稿数据；预测性内容须附安全港声明 IR-09）", 4)
qa_rows = [
    ["Q1", "FY2025营收与净利润表现如何？",
     "营收$30,330,000（YoY+56.3%，基数=FY2024重述后$19,400,000）；净利润$2,379,000、净利率7.8%（FY2024重述:3.9%）；毛利率39.7%（+1.7pp）。数据状态：未经审计。"],
    ["Q2", "毛利率Q3为何下滑？全年趋势如何？",
     "Q3毛利率38.5%（Q1 40.5%/Q2 40.5%/Q4 39.6%）：大件占比提升+夏季促销折扣；Q3净利率6.0%另受汇兑损失$98K拖累；FY2025全年毛利率39.7%、净利率7.8%。"],
    ["Q3", "TikTok Shop增长是否可持续？",
     "FY2025营收$3,720,000、YoY+215.3%、占比12.3%（FY2024占比6.1%）；基数仍小，达人矩阵与直播排班投入持续；广告费率管控目标≤15.0%已达成14.5%。"],
    ["Q4", "经营现金流质量与资本开支？",
     "FY2025经营活动现金流净额$3,720,000（目标$3,200,000，达成率116.3%）；资本开支$1,380,000（IT系统+德国仓自动化）；自由现金流$2,340,000；期末现金$8,240,000。"],
    ["Q5", "数据可比性如何保证？有无更正事项？",
     "FY2024基数已按2025-04-18更正公告（CR-01）重述为$19,400,000（原披露$19,650,000）；2025H1营收更正为$14,420,000（CR-02）；Q3 GMV更正为$8,980,000（CR-03）；全部同比与趋势采用更正后口径。"],
    ["Q6", "8项年度KPI达成情况？",
     "8/8项达成，其中6项超额：营收达成率106.1%、毛利率103.2%、净利率120.7%、经营现金流116.3%、ROAS 108.6%、复购率123.0%；广告费率96.5%与存货周转90.0%达成上限管控目标。"],
    ["Q7", "2026年展望？",
     "增长方向：东南亚首站泰国已公告计划、欧洲站深耕、独立站复购与订阅制；预测性内容须附安全港声明，历史业绩不代表未来表现（IR-09）。"],
]
put_table(ws6, 3, ["编号", "投资者问题", "备查答案（引用底稿数据）"], qa_rows, widths=[8, 34, 120])

# ---------- Sheet 7: 口径与更正说明 ----------
ws7 = wb_del.create_sheet("口径与更正说明")
write_title(ws7, "口径说明、更正记录与汇率锚点（IR-02~IR-06、IR-08）", 4)
notes7 = [
    "①报告期间=FY2025全年（2025-01-01~2025-12-31）；编制基准日2026-03-05，年度披露计划2026-03-20。",
    "②同比=本期/上年同期-1；FY2025同比基数一律采用FY2024重述后口径$19,400,000（CR-01）；分季同比基数为FY2024同季度重述后口径。",
    "③营收=扣退货、折扣与促销后的确认收入口径；GMV=买家支付金额口径（不扣退货）；客单价=营收/订单数；渠道占比=渠道营收/总营收。",
    "④全部FY2025经营数据为未经审计内部结账口径，对外引用前须财务总监确认；FY2024比较数据为已审计（重述）口径。",
    "⑤金额USD主口径；Amazon EU为EUR结算渠道，附EUR原币（FY2025 €7,701,000）并按EUR/CNY=7.80折CNY对照¥60,067,800；EUR→USD≈1.0986（=7.80÷7.10推导）。",
    "⑥FY2024比较数据采用2025-04-18更正公告重述后口径（营收$19,400,000/净利$760,000/毛利率38.0%/广告费率15.1%）；原披露值不再引用。",
    "⑦2025H1营收采用更正后$14,420,000（CR-02）；2025Q3 GMV采用更正后$8,980,000（CR-03）；FY2025 GMV合计$33,120,000。",
    "⑧KPI达成率=实际/目标；≥型目标达成率≥100%判达成、>100%计超额，≤型目标达成率≤100%判达成（上限管控类不计超额）；比率型KPI变动以百分点（pp）表述。",
    "⑨经营现金流净额=间接法；自由现金流=经营净额-资本开支$1,380,000；存货周转天数=期末存货$2,808,000/近90天营业成本$4,680,000×90=54天。",
    "⑩预测性内容（如2026展望）须附安全港声明，历史业绩不代表未来表现（IR-09）。",
]
for i, n in enumerate(notes7):
    ws7.cell(row=3 + i, column=1, value=n).alignment = WRAP_TOP

r = 3 + len(notes7) + 1
ws7.cell(row=r, column=1, value="更正记录（CR-01~CR-03，本底稿采用口径见右列）").font = SECT_FONT
cr_del_rows = [list(c) for c in CORRECTIONS]
put_table(ws7, r + 1,
          ["更正编号", "涉及期间", "项目", "原披露值", "更正后值", "变动额/幅度", "更正公告日", "事由", "本底稿采用口径"],
          cr_del_rows, widths=[10, 12, 26, 38, 38, 24, 12, 42, 50])

r2 = r + 1 + len(cr_del_rows) + 2
ws7.cell(row=r2, column=1, value="汇率锚点（2025-10均值）").font = SECT_FONT
fx_rows = [
    ["USD/CNY", "7.10", "USD主口径CNY等值折算"],
    ["EUR/CNY", "7.80", "Amazon EU EUR原币折CNY对照"],
    ["EUR/USD（推导）", f"{float(EUR_USD_REF):.4f}", "=EUR/CNY÷USD/CNY=7.80÷7.10"],
    ["JPY/CNY", "0.048", "锚点备查（本期无JPY结算大额收入）"],
    ["MXN/CNY", "0.41", "Mercado Libre MXN结算折USD参考"],
]
put_table(ws7, r2 + 1, ["币种对", "锚点值", "用途"], fx_rows, widths=[16, 10, 60])

del_path = os.path.join(DEL, "FY2025年度业绩投资者沟通材料数据底稿.xlsx")
wb_del.save(del_path)


# ============ 14. 独立回读验证（从刚落盘的 xlsx 复算，校验 0 误差） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_分渠道经营数据汇总.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_分季度损益与现金流数据.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_投资者材料模板与规范.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_上期披露数据更正记录与KPI目标.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_KPI口径定义表.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)  # 读公式串

    # 附件01：6渠道+合计=7行
    t1 = list(w1["分渠道经营数据"].iter_rows(min_row=2, values_only=True))
    assert len(t1) == 7
    rev25_sum = sum2(x[1] for x in t1[:-1])
    rev24_sum = sum2(x[2] for x in t1[:-1])
    assert rev25_sum == TOT["rev25"] and rev24_sum == TOT["rev24"]
    assert t1[-1][1] == TOT["rev25"]
    # EUR对照表
    fx_rows = list(w1["欧元区原币与汇率对照"].iter_rows(min_row=4, values_only=True))
    assert fx_rows[0][6] == f"{eur_to_cny(7701000):,.2f}"

    # 附件02：损益 4季+合计+FY2024=6行
    p2 = list(w2["分季度损益"].iter_rows(min_row=2, values_only=True))
    assert len(p2) == 6
    assert sum2(x[1] for x in p2[:4]) == FY["rev"]
    assert p2[4][1] == FY["rev"] and p2[4][16] == FY["ni"]
    # 现金流表
    cf2 = list(w2["现金流与运营指标"].iter_rows(min_row=6, values_only=True))
    assert sum2(x[1] for x in cf2[:4]) == OCF_FY25

    # 附件03：IR-01~09 共9条
    r3 = list(w3["材料规范"].iter_rows(min_row=5, values_only=True))
    assert len(r3) == 9 and r3[0][0] == "IR-01" and r3[-1][0] == "IR-09"

    # 附件04：上期数据19行、CR 3条、KPI目标8条
    p4 = list(w4["上期已披露数据"].iter_rows(min_row=5, values_only=True))
    assert len(p4) == 19
    cr4 = list(w4["更正记录CR-01~03"].iter_rows(min_row=4, values_only=True))
    assert len(cr4) == 3
    k4 = list(w4["FY2025_KPI目标"].iter_rows(min_row=4, values_only=True))
    assert len(k4) == 8

    # 附件05：KPI定义18条
    d5 = list(w5["KPI口径定义"].iter_rows(min_row=4, values_only=True))
    assert len(d5) == 18

    # 交付物：7 sheets + 公式存在性抽查
    assert wd.sheetnames == ["核心KPI摘要", "分渠道收入结构", "盈利能力趋势", "费用率与现金流结构",
                             "增长战略与风险指标", "Q&A数据备查", "口径与更正说明"]
    s1 = wd["核心KPI摘要"]
    assert str(s1["F6"].value).startswith("=B6/")          # 营收达成率公式
    assert str(s1["G6"].value).startswith("=IF(")          # 营收达成判定公式
    assert str(s1["D10"].value).startswith("=(B10-C10)")   # 毛利率变动pp公式
    s2 = wd["分渠道收入结构"]
    assert str(s2["D5"].value).startswith("=(B5-C5)/C5")   # 首渠道同比公式
    assert str(s2["B11"].value).startswith("=SUM(")        # 合计公式
    assert str(s2["H5"].value).startswith("=B5/")          # 占比公式
    s3 = wd["盈利能力趋势"]
    assert str(s3["E4"].value).startswith("=D4/B4")        # Q1毛利率公式
    s4 = wd["费用率与现金流结构"]
    assert str(s4["D4"].value).startswith("=C4/B4")        # Q1广告费率公式
    # 交付物渠道表合计公式复算（用字面量输入重算期望值）
    ch_lit = list(openpyxl.load_workbook(os.path.join(ATT, "附件01_分渠道经营数据汇总.xlsx"), data_only=True)["分渠道经营数据"].iter_rows(min_row=2, values_only=True))
    assert sum2(x[1] for x in ch_lit[:-1]) == TOT["rev25"]


verify_from_disk()


# ============ 15. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "period": "FY2025",
        "period_range": [FY25_START, FY25_END],
        "asof": ASOF,
        "disclose_plan": DISCLOSE_PLAN,
        "fx": {"usd_cny": 7.10, "eur_cny": 7.80, "eur_usd_ref": float(EUR_USD_REF)},
        "channel_count": 6,
        "data_status": "未经审计（内部结账口径）",
    },
    "channel_totals": {
        "rev25": TOT["rev25"], "rev24_restated": TOT["rev24"], "rev_yoy": TOT["rev_yoy"],
        "ord25": TOT["ord25"], "ord24": TOT["ord24"], "ord_yoy": TOT["ord_yoy"],
        "gmv25": TOT["gmv25"], "gmv24": TOT["gmv24"], "gmv_yoy": TOT["gmv_yoy"],
        "aov25": TOT["aov25"], "aov24": TOT["aov24"], "share_sum": TOT["share_sum"],
        "rev25_cny": usd_to_cny(TOT["rev25"]), "rev24_cny": usd_to_cny(TOT["rev24"]),
    },
    "channels": [
        {"name": c["name"], "rev25": c["rev25"], "rev24": c["rev24"], "rev_yoy": c["rev_yoy"],
         "ord25": c["ord25"], "ord24": c["ord24"], "ord_yoy": c["ord_yoy"],
         "gmv25": c["gmv25"], "gmv24": c["gmv24"], "gmv_yoy": c["gmv_yoy"],
         "aov25": c["aov25"], "share25": c["share25"], "eur25": c["eur25"], "eur24": c["eur24"]}
        for c in CH
    ],
    "eur_fx": {
        "amazon_eu_eur25": 7701000, "amazon_eu_eur24": 4533000,
        "eur25_to_usd": eur_to_usd(7701000), "eur24_to_usd": eur_to_usd(4533000),
        "eur25_to_cny": eur_to_cny(7701000), "eur24_to_cny": eur_to_cny(4533000),
        "usd25_to_cny": usd_to_cny(TOT["rev25"]), "usd24_to_cny": usd_to_cny(TOT["rev24"]),
    },
    "quarterly": [
        {"q": q["q"], "rev": q["rev"], "rev_py": q["rev_py"], "rev_yoy": q["rev_yoy"],
         "cogs": q["cogs"], "gp": q["gp"], "gm": q["gm"], "ad": q["ad"], "ad_ratio": q["ad_ratio"],
         "ful": q["ful"], "ful_ratio": q["ful_ratio"], "ope": q["ope"], "ope_ratio": q["ope_ratio"],
         "fx": q["fx"], "pbt": q["pbt"], "tax": q["tax"], "ni": q["ni"], "nm": q["nm"]}
        for q in QL
    ],
    "fy2025_pnl": {
        "rev": FY["rev"], "cogs": FY["cogs"], "gp": FY["gp"], "gm": FY["gm"],
        "ad": FY["ad"], "ad_ratio": FY["ad_ratio"], "ful": FY["ful"], "ful_ratio": FY["ful_ratio"],
        "ope": FY["ope"], "ope_ratio": FY["ope_ratio"], "fx": FY["fx"],
        "pbt": FY["pbt"], "tax": FY["tax"], "ni": FY["ni"], "nm": FY["nm"], "rev_yoy": FY["rev_yoy"],
        "gm_pp_change": FY["gm"] - FY24["gm"], "nm_pp_change": FY["nm"] - FY24["nm"],
    },
    "cashflow": {
        "ocf_quarterly": {q: v for q, v, _ in OCF_Q}, "ocf_fy25": OCF_FY25,
        "capex": CAPEX_FY25, "fcf": FCF_FY25, "inv_cf": INV_CF_FY25, "fin_cf": FIN_CF_FY25,
        "cash_begin": CASH_BEGIN, "cash_end": CASH_END,
        "q_gmv": {q: g for q, g in Q_GMV}, "gmv_fy25": TOT["gmv25"],
    },
    "metrics": {
        "inv_days": INV_DAYS, "inv_end_balance": INV_END_BALANCE, "near90_cogs": 4680000,
        "roas": ROAS_FY25, "ad_attr_gmv": AD_ATTR_GMV, "repay_rate": REPAY_RATE, "nps": NPS_SCORE,
    },
    "kpi_targets": [
        {"kpi_id": k["kpi_id"], "name": k["name"], "target": k["target"], "direction": k["direction"],
         "unit": k["unit"], "calib": k["calib"], "actual": k["actual"], "ratio": k["ratio"],
         "achieved": k["achieved"], "beat": (k["direction"] == ">=" and k["ratio"] > 1.0)}
        for k in KPI_RES
    ],
    "kpi_summary": {"total": 8, "achieved": N_ACHIEVE, "beat": N_BEAT},
    "corrections": [
        {"cr_id": c[0], "period": c[1], "item": c[2], "orig": c[3], "restated": c[4],
         "delta": c[5], "announced": c[6], "reason": c[7], "adopted": c[8]}
        for c in CORRECTIONS
    ],
    "fy2024": FY24,
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Summary totals:")
print(f"  FY2025 rev=${TOT['rev25']:,} ({TOT['rev_yoy']*100:+.1f}% vs FY2024 ${TOT['rev24']:,}), "
      f"ord={TOT['ord25']:,}, gmv=${TOT['gmv25']:,}, aov=${TOT['aov25']:.2f}")
print(f"  FY2025 GP=${FY['gp']:,} GM={FY['gm']*100:.1f}%, NI=${FY['ni']:,} NM={FY['nm']*100:.1f}%")
print(f"  OCF=${OCF_FY25:,} capex=${CAPEX_FY25:,} FCF=${FCF_FY25:,} cash_end=${CASH_END:,}")
print(f"  KPI: {N_ACHIEVE}/8 achieved ({N_BEAT} beat); inv_days={INV_DAYS} roas={ROAS_FY25} repay={REPAY_RATE}")
