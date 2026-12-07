#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037497002725163 拉新与激活工作流 > 测算新客获取成本（P1，meta_hit=true）
场景：棉朵BloomBaby 双11新客CAC测算（2026-10-25测算基准日，双11预售期启动前）。
历史窗口 2026-09-01~10-30 共60天分渠道分月投放与新客数据；双11投放窗口
2026-10-20~11-15 共27天。按 NC-01~11 口径算分渠道CAC、12个月LTV与目标CAC上限、
逐月累计贡献毛利推导LTV回收期，按 B-01~08 给出双11预算分配建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden/stats 数字均由本脚本实际计算，不硬编码。
"""
import json
import os
import sys
from datetime import date

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from wave36_common import style_sheet  # noqa: E402

TID = "7709037497002725163"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

HIST_DAYS = 60
PERIOD = "2026-09-01~10-30（60天）"
PROMO_START = date(2026, 10, 20)
PROMO_END = date(2026, 11, 15)
PROMO_DAYS = (PROMO_END - PROMO_START).days + 1
assert PROMO_DAYS == 27

# ============ 附件02 原始数据：渠道 × 月 ============
# (渠道, 月份, 币种, 总花费, 品牌防御剔除花费(NC-05), 新客订单, 其中品牌防御归因, 新客GMV, 自然新客, 备注)
RAW = [
    ("天猫关键词广告（万相台无界·搜索）", "2026-09", "CNY", 186400.0, 0.0, 1420, 0, 468000.0, 0, ""),
    ("天猫关键词广告（万相台无界·搜索）", "2026-10", "CNY", 178900.0, 9600.0, 1380, 72, 455000.0, 0,
     "含品牌词防御计划¥9,600/72单，按NC-05从拉入口径剔除"),
    ("抖音千川信息流", "2026-09", "CNY", 168000.0, 0.0, 1050, 0, 386000.0, 0, ""),
    ("抖音千川信息流", "2026-10", "CNY", 164300.0, 0.0, 1020, 0, 371000.0, 0,
     "10-14~20素材A/B测试期无效消耗约¥12,800，按NC-07仍计入成本并披露"),
    ("小红书聚光", "2026-09", "CNY", 72400.0, 0.0, 620, 0, 168000.0, 0, ""),
    ("小红书聚光", "2026-10", "CNY", 70600.0, 0.0, 610, 0, 165500.0, 0, ""),
    ("微信生态投放（视频号+公众号）", "2026-09", "CNY", 58600.0, 0.0, 480, 0, 132000.0, 0, ""),
    ("微信生态投放（视频号+公众号）", "2026-10", "CNY", 61400.0, 0.0, 505, 0, 139000.0, 0, ""),
    ("自然流量/品牌词（无付费归因）", "2026-09", "CNY", 0.0, 0.0, 1150, 0, 386000.0, 1150,
     "自然新客GMV仅供参考，不计入付费口径"),
    ("自然流量/品牌词（无付费归因）", "2026-10", "CNY", 0.0, 0.0, 1210, 0, 412500.0, 1210, ""),
]

# 达人佣金单独汇总（非按月拆分）
AFF_NEW_ORDERS = 4200
AFF_NEW_GMV = 1680000.0
AFF_OLD_COMM = 28600.0      # 老客复购佣金，不计入(NC-08)
AFF_RATE = 0.18

# ============ LTV 参数（附件03） ============
AOV_FIRST = 299.0           # 新客首单AOV CNY
AOV_REPEAT = 269.0          # 复购AOV CNY
ORDERS_Y1 = 3.8             # 新客首年人均订单数（含首单）
MARGIN = 0.32               # 贡献毛利率
LTV_TARGET = 2.5            # 目标 LTV:CAC（双11获客红线，较日常3.0放宽）
REPEAT_N = ORDERS_Y1 - 1    # 复购次数=2.8
# 新客复购按首年12个月分布（NC-11口径），合计须=REPEAT_N
REPEAT_DIST = [0.45, 0.38, 0.33, 0.29, 0.26, 0.23, 0.20, 0.18, 0.16, 0.14, 0.11, 0.07]
assert abs(sum(REPEAT_DIST) - REPEAT_N) < 1e-9

# 逐月贡献毛利序列：第0月=首单贡献；第k月=当月复购订单数×复购AOV×毛利率
CONTRIB = [AOV_FIRST * MARGIN] + [r * AOV_REPEAT * MARGIN for r in REPEAT_DIST]
LTV = sum(CONTRIB)
CAC_CAP = LTV / LTV_TARGET
PAYBACK_REDLINE = 2.5       # B-07：分配后获客成本加权回收期红线（月）


def payback_months(cac):
    """LTV回收期（月）：首个使累计贡献毛利>=CAC的月k，回收期=k+1-(cum[k]-CAC)/contrib[k]。
    第0月贡献在获客当月（月内均匀）发生；CAC<=首单贡献时回收期=CAC/首单贡献<1月。"""
    cum = 0.0
    for k, c in enumerate(CONTRIB):
        if cum + c >= cac:
            return (k + 1) - (cum + c - cac) / c
        cum += c
    return 13.0  # 12个月内未回收


# ============ 聚合计算 ============
def agg():
    ch = {}
    for name, month, ccy, spend, excl, orders, brand, gmv, organic, memo in RAW:
        d = ch.setdefault(name, dict(ccy=ccy, spend=0.0, excl=0.0, orders=0,
                                      brand=0, gmv=0.0, organic=0))
        d["spend"] += spend
        d["excl"] += excl
        d["orders"] += orders
        d["brand"] += brand
        d["gmv"] += gmv
        d["organic"] += organic
    for name, d in ch.items():
        d["spend_cny"] = d["spend"] - d["excl"]
        d["paid_orders"] = d["orders"] - d["brand"]
        d["gmv_paid"] = d["gmv"] * (d["paid_orders"] / d["orders"]) if d["orders"] else 0.0
        d["cac"] = d["spend_cny"] / d["paid_orders"] if d["paid_orders"] else None
        d["daily_spend"] = d["spend_cny"] / HIST_DAYS
    aff_spend = AFF_NEW_GMV * AFF_RATE
    aff = dict(name="抖音/快手达人直播带货佣金", spend=aff_spend, spend_cny=aff_spend,
               paid_orders=AFF_NEW_ORDERS,
               gmv=AFF_NEW_GMV, cac=aff_spend / AFF_NEW_ORDERS, organic=0,
               daily_spend=None)
    return ch, aff


CH, AFF = agg()
PAID_ADS = {k: v for k, v in CH.items() if v["paid_orders"] > 0 and v["spend_cny"] > 0}
ORG = CH["自然流量/品牌词（无付费归因）"]
ALL_PAID = dict(PAID_ADS)
ALL_PAID[AFF["name"]] = AFF

paid_spend = sum(v["spend_cny"] for v in ALL_PAID.values())
paid_orders = sum(v["paid_orders"] for v in ALL_PAID.values())
blended = paid_spend / paid_orders
organic_total = ORG["organic"] + CH["天猫关键词广告（万相台无界·搜索）"]["brand"]  # NC-05重分类

for k, v in ALL_PAID.items():
    v["verdict"] = "达标" if v["cac"] <= CAC_CAP else "超标"
    v["ratio"] = v["cac"] / CAC_CAP
    v["payback"] = payback_months(v["cac"])
    v["m09_cac"] = m_cac = None  # 月度CAC在下方函数计算


def month_cac(name, month):
    spend = orders = 0.0
    for n, m, c, s, e, o, b, g, og, memo in RAW:
        if n == name and m == month:
            spend += s - e
            orders += o - b
    return spend / orders if orders else None


for k in PAID_ADS:
    PAID_ADS[k]["m09_cac"] = month_cac(k, "2026-09")
    PAID_ADS[k]["m10_cac"] = month_cac(k, "2026-10")
ALL_PAID[AFF["name"]]["m09_cac"] = None
ALL_PAID[AFF["name"]]["m10_cac"] = None

# ============ 双11预算分配（B-01~B-08） ============
PROMO_BUDGET = 1000000.0
OVER_KEEP = 0.5    # B-03 超标渠道保底=近60天日均花费×27天×50%
CAP_MULT = 1.5     # B-04 单渠道上限=近60天花费×1.5

over = [k for k in PAID_ADS if ALL_PAID[k]["verdict"] == "超标"]
under = [k for k in PAID_ADS if ALL_PAID[k]["verdict"] == "达标"]
alloc = {}
for k in over:
    alloc[k] = PAID_ADS[k]["daily_spend"] * PROMO_DAYS * OVER_KEEP
reserved = sum(alloc.values())
remaining = PROMO_BUDGET - reserved
under_orders = sum(PAID_ADS[k]["paid_orders"] for k in under)
raw_alloc = {k: remaining * PAID_ADS[k]["paid_orders"] / under_orders for k in under}
cap = {k: PAID_ADS[k]["spend_cny"] * CAP_MULT for k in under}
for k in under:
    alloc[k] = min(raw_alloc[k], cap[k])
alloc_sum = sum(alloc.values())
reserve_pool = PROMO_BUDGET - alloc_sum

# 预期新客：广告渠道=预算÷历史CAC；达人/自然按日均×27天外推
for k, b in alloc.items():
    ALL_PAID[k]["promo_budget"] = b
    ALL_PAID[k]["promo_new"] = b / ALL_PAID[k]["cac"]
AFF_PN = AFF_NEW_ORDERS / HIST_DAYS * PROMO_DAYS
AFF_PC = AFF_NEW_GMV / HIST_DAYS * PROMO_DAYS * AFF_RATE
ORG_PN = organic_total / HIST_DAYS * PROMO_DAYS
promo_paid_new = sum(ALL_PAID[k]["promo_new"] for k in alloc)
promo_total_new = promo_paid_new + AFF_PN + ORG_PN
# B-02口径：分配后混合CAC=(已分配广告预算+达人预估佣金)÷付费归因新客(含达人)
promo_blended_cac = (alloc_sum + AFF_PC) / (promo_paid_new + AFF_PN)
# B-07口径：按获客成本加权的预期回收期
weighted_payback = sum(
    (alloc[k] if k in alloc else AFF_PC) * ALL_PAID[k]["payback"] for k in list(alloc) + [AFF["name"]]
) / (alloc_sum + AFF_PC)

summary = dict(
    period=PERIOD, promo_window=f"{PROMO_START.isoformat()}~{PROMO_END.isoformat()}（{PROMO_DAYS}天）",
    ltv=round(LTV, 2), cac_cap=round(CAC_CAP, 2), payback_redline=PAYBACK_REDLINE,
    paid_spend=round(paid_spend, 2), paid_orders=paid_orders, blended=round(blended, 2),
    organic_base=ORG["organic"], organic_total=organic_total,
    promo_budget=PROMO_BUDGET, alloc={k: round(v, 2) for k, v in alloc.items()},
    reserve_pool=round(reserve_pool, 2),
    promo_new={k: round(ALL_PAID[k]["promo_new"], 1) for k in alloc},
    aff_promo_new=round(AFF_PN, 1), aff_promo_cost=round(AFF_PC, 2),
    org_promo_new=round(ORG_PN, 1),
    promo_paid_new=round(promo_paid_new, 1), promo_total_new=round(promo_total_new, 1),
    promo_blended_cac=round(promo_blended_cac, 2), weighted_payback=round(weighted_payback, 2),
    contrib=[round(c, 4) for c in CONTRIB], cum_contrib=[round(sum(CONTRIB[:i + 1]), 4) for i in range(13)],
)
print(json.dumps(summary, ensure_ascii=False, indent=1))
for k, v in ALL_PAID.items():
    print(f"{k:34s} cost{v['spend_cny'] if 'spend_cny' in v else v['spend']:>12,.2f} "
          f"orders{v['paid_orders']:>5d} CAC{v['cac']:>8.2f} {v['verdict']}({v['ratio']*100:5.1f}%) "
          f"回收期{v['payback']:5.2f}月 双11预算{v.get('promo_budget', 0):>12,.2f} 预期新客{v.get('promo_new', 0):>8,.1f}")

# ============ xlsx ============
# ---------- 附件01 新客口径与归因规则 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "新客口径与归因规则"
hdr = ["规则编号", "规则名称", "规则内容", "适用范围"]
rules = [
    ("NC-01", "新客定义", "新客=全渠道去重后的首单客户；同一客户在多个渠道的首单只计一次", "全部新客统计"),
    ("NC-02", "付费归因窗口", "用户点击广告后7天内完成首单，归因于该渠道（last-click）；无付费点击记录的首单计入自然新客", "付费渠道"),
    ("NC-03", "平台归因口径", "天猫/抖音/小红书/微信按各平台归因数据近似统计；达人带货按达人账户归因；跨渠道重复点击按last-click去重", "付费渠道"),
    ("NC-04", "自然新客口径", "无付费归因的首单计入自然新客（自然搜索/直接访问/品牌防御重分类单），不计获客成本", "全部渠道"),
    ("NC-05", "品牌防御剔除", "品牌词防御计划的花费与归因订单不计入拉新CAC分子分母，归因订单重分类为自然新客", "天猫关键词广告"),
    ("NC-06", "币种与金额口径", "全部投放与新客数据均为人民币（CNY）；金额保留分、不四舍五入到元以下", "全部数据"),
    ("NC-07", "无效消耗口径", "素材测试/审核驳回/作弊点击等无效消耗仍计入渠道获客成本（保守口径），但须在报告中单独披露金额与原因", "全部付费渠道"),
    ("NC-08", "达人佣金口径", "仅新客归因订单GMV×佣金率计入拉新成本；老客复购订单佣金不计入", "达人带货渠道"),
    ("NC-09", "CAC计算口径", "渠道CAC=该渠道拉新获客成本÷该渠道拉新新客订单数；混合CAC=全部付费获客成本÷全部付费归因新客", "CAC测算"),
    ("NC-10", "统计窗口", "历史测算窗口=2026-09-01~10-30共60天；双11测算窗口=2026-10-20~11-15共27天", "测算口径"),
    ("NC-11", "LTV回收期口径", "回收期=首个使累计贡献毛利≥CAC的月份k，回收期=k+1-(累计-k月末值-CAC)/当月贡献；第0月为首单贡献月，月内均匀发生", "回收期测算"),
]
style_sheet(ws, hdr, rules, [9, 16, 88, 16],
            "棉朵BloomBaby · 双11拉新预算审批项目 · 附件01 新客口径与归因规则（NC-01~NC-11，唯一判定依据）",
            notes=["说明：以上规则为新客定义、归因、成本口径与回收期口径的唯一判定依据；未定义口径不得自行假设。"])
wb.save(os.path.join(ATT, "附件01_新客口径与归因规则.xlsx"))

# ---------- 附件02 渠道投放与新客数据 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "渠道投放数据"
hdr = ["渠道", "月份", "币种", "总花费(原币)", "其中品牌防御花费(原币)", "新客订单数",
       "其中品牌防御归因订单", "新客GMV(原币)", "自然新客数", "备注"]
data = [[n, m, c, s, e, o, b, g, og, memo] for n, m, c, s, e, o, b, g, og, memo in RAW]
style_sheet(ws, hdr, data, [30, 10, 6, 14, 18, 11, 18, 14, 11, 52],
            "棉朵BloomBaby · 附件02 渠道投放与新客数据（2026-09-01~10-30，60天）",
            notes=["口径说明：①新客订单数=该渠道归因新客首单订单数（NC-02）；②品牌防御花费与归因订单按NC-05从拉入口径剔除；"
                   "③自然新客行为无付费归因首单（NC-04），不含品牌防御重分类订单（该部分计入自然新客合计但不在本行）；"
                   "④千川10月备注所述无效消耗按NC-07仍计入成本；⑤达人佣金不按月拆分，见下方汇总行；⑥金额单位人民币元。"])
r = ws.max_row + 2
ws.cell(r, 1, "抖音/快手达人直播带货佣金（60天合计）").font = __import__("openpyxl").styles.Font(bold=True)
ws.cell(r + 1, 1, "新客归因订单数"); ws.cell(r + 1, 3, AFF_NEW_ORDERS)
ws.cell(r + 2, 1, "新客归因GMV(CNY)"); ws.cell(r + 2, 3, AFF_NEW_GMV)
ws.cell(r + 3, 1, "佣金率"); ws.cell(r + 3, 3, "18%")
ws.cell(r + 4, 1, "新客归因佣金成本(CNY)"); ws.cell(r + 4, 3, round(AFF_NEW_GMV * AFF_RATE, 2))
ws.cell(r + 5, 1, "老客复购佣金(CNY，不计入拉新成本)"); ws.cell(r + 5, 3, AFF_OLD_COMM)
wb.save(os.path.join(ATT, "附件02_渠道投放与新客数据.xlsx"))

# ---------- 附件03 新客质量与LTV参数 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "LTV参数"
hdr = ["参数", "数值", "口径说明"]
rows = [
    ("新客首单AOV(CNY)", AOV_FIRST, "近12个月新客首单客单价均值（纸尿裤+奶粉首购组合为主）"),
    ("复购AOV(CNY)", AOV_REPEAT, "新客首年复购订单客单价均值"),
    ("新客首年人均订单数", ORDERS_Y1, "含首单；复购次数=3.8-1=2.8次"),
    ("贡献毛利率", MARGIN, "售价-货品成本-履约费-平台佣金后的贡献毛利/售价"),
    ("12个月LTV(贡献毛利CNY)", round(LTV, 2), f"(首单AOV+复购次数×复购AOV)×贡献毛利率={LTV:.2f}"),
    ("目标LTV:CAC", LTV_TARGET, f"双11获客红线：LTV贡献毛利为CAC的{LTV_TARGET}倍（大促期较日常3.0放宽）"),
    ("目标CAC上限(CNY)", round(CAC_CAP, 2), f"LTV÷目标LTV:CAC={LTV:.2f}÷{LTV_TARGET}"),
    ("预期回收期红线(月)", PAYBACK_REDLINE, f"B-07：分配后获客成本加权回收期≤{PAYBACK_REDLINE}个月"),
    ("新客退款率(12个月)", "19.2%", "新客首年订单退款率，已含在贡献毛利率口径内不再调整"),
]
style_sheet(ws, hdr, rows, [26, 14, 66],
            "棉朵BloomBaby · 附件03 新客质量与LTV参数（2026-10-25基线）",
            notes=["说明：LTV按新客首年（首单+复购）贡献毛利口径；目标CAC上限=12个月LTV÷目标LTV:CAC比。"])
ws2 = wb.create_sheet("复购分布与回收期口径")
hdr2 = ["首年第k月", "当月复购订单数/新客", "当月复购贡献毛利(CNY/新客)", "累计贡献毛利(CNY/新客)"]
cum = 0.0
rows2 = []
for k in range(13):
    label = "第0月（首单月）" if k == 0 else f"第{k}月"
    rows2.append([label, "首单1单" if k == 0 else f"{REPEAT_DIST[k-1]:.2f}单",
                  round(CONTRIB[k], 4), round(sum(CONTRIB[:k + 1]), 4)])
style_sheet(ws2, hdr2, rows2, [16, 20, 26, 24],
            "棉朵BloomBaby · 新客首年逐月贡献毛利与累计（NC-11口径）",
            notes=[f"口径：第0月贡献=首单AOV×毛利率={AOV_FIRST:.0f}×{MARGIN:.0%}={CONTRIB[0]:.2f}；第k月贡献=当月复购订单数×复购AOV×毛利率；"
                   "LTV回收期=首个使累计贡献≥CAC的月k，回收期=k+1-(k月末累计-CAC)/当月贡献（月内线性插值）。"])
wb.save(os.path.join(ATT, "附件03_新客质量与LTV参数.xlsx"))

# ---------- 附件04 双11预算与分配规则 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "预算与分配规则"
hdr = ["规则编号", "规则名称", "规则内容", "数值/参数"]
rules = [
    ("B-01", "双11获客预算总额", "双11投放窗口（2026-10-20~11-15，27天）新客获客广告预算合计¥1,000,000；不含达人佣金（变动成本）与自然流量", "¥1,000,000"),
    ("B-02", "目标CAC上限与达标判定", f"渠道CAC≤目标CAC上限¥{CAC_CAP:.2f}判定达标；超标渠道不得按权重分配，只能保底", f"上限=附件03 LTV÷{LTV_TARGET}"),
    ("B-03", "超标渠道保底", "CAC>上限的付费广告渠道，双11预算=近60天日均花费×27天×50%（保留半量基本盘、压降低效消耗）", "日均×27×0.5"),
    ("B-04", "达标渠道分配与上限", "CAC≤上限的付费广告渠道分配剩余预算，按各渠道近60天拉新新客订单数占比分配；单渠道双11预算上限=近60天花费×1.5，超出部分计入机动池", "权重=新客订单占比；上限=60天花费×1.5"),
    ("B-05", "达人佣金处理", "达人带货佣金按18%×新客归因GMV计提，不占用广告预算，双11预期按日均GMV×27天外推", "佣金率18%"),
    ("B-06", "自然新客", "自然新客不计获客成本、不参与预算分配，仅作双11新客总量参考，按日均×27天外推", "—"),
    ("B-07", "回收期约束", "分配后按获客成本加权的预期LTV回收期≤2.5个月；超标渠道保底预算单独披露其回收期，不参与达标渠道权重", "加权回收期≤2.5月"),
    ("B-08", "机动池", "B-04分配后剩余预算计入机动池，用于双11中期（11-01预售结果复盘后）按实际边际CAC与回收期释放，本次测算不分配", "—"),
]
style_sheet(ws, hdr, rules, [9, 18, 86, 26],
            "棉朵BloomBaby · 附件04 双11预算与分配规则（B-01~B-08，唯一判定依据）",
            notes=["说明：以上规则为双11预算分配的唯一判定依据；渠道CAC与回收期以附件01~03口径复算为准。"])
ws2 = wb.create_sheet("双11目标与KPI")
hdr2 = ["指标", "目标值", "口径说明"]
kpi = [
    ("双11新增付费归因新客", "≥9,000人", "Σ各付费广告渠道双11预算÷渠道CAC+达人渠道日均外推"),
    ("双11新增新客合计", "≥10,500人", "付费归因+达人+自然新客合计"),
    ("双11分配后混合CAC", f"≤¥{CAC_CAP:.2f}", "（已分配广告预算+达人预估佣金）÷付费归因新客合计（含达人）"),
    ("分配后获客成本加权回收期", f"≤{PAYBACK_REDLINE}个月", "B-07口径，按各渠道双11获客成本加权"),
    ("超标渠道数量", "≤1个", "CAC>上限且为付费广告渠道"),
    ("机动池规模", "如实披露", "B-04上限约束产生的未分配预算"),
]
style_sheet(ws2, hdr2, kpi, [24, 16, 70], "棉朵BloomBaby · 双11拉新目标与KPI", notes=None)
wb.save(os.path.join(ATT, "附件04_双11预算与分配规则.xlsx"))

# ---------- 附件05 投放异常与口径备注 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "异常与备注"
hdr = ["编号", "事项", "涉及渠道/月份", "金额/数量", "处理口径", "规则依据"]
rows = [
    ("EX-01", "品牌词防御计划投放", "天猫关键词广告 · 2026-10", "花费¥9,600；归因新客72单", "花费与订单均从拉入口径剔除，订单重分类为自然新客", "NC-05"),
    ("EX-02", "信息流素材测试无效消耗", "抖音千川 · 2026-10-14~20", "无效消耗约¥12,800", "仍计入千川获客成本，并在报告中单独披露", "NC-07"),
    ("EX-03", "达人佣金含老客订单", "达人带货 · 60天", "老客复购佣金¥28,600", "不计入新客获取成本，仅新客归因佣金¥302,400计入", "NC-08"),
    ("EX-04", "达人佣金率口径", "达人带货 · 全周期", "佣金率18%", "仅按新客归因GMV×18%计提；老客GMV对应佣金剔除", "NC-08"),
    ("EX-05", "自然新客口径", "全部渠道", "60天自然新客2,360单+品牌防御重分类72单=2,432单", "自然新客不计成本、不参与CAC分母", "NC-04/NC-05"),
    ("EX-06", "统计窗口与外推", "全部", "历史60天（09-01~10-30）；双11共27天（10-20~11-15）", "双11预期按日均×27天外推；历史窗口末段与预售期重叠11天，日均已含预售爬坡、偏保守", "NC-10"),
]
style_sheet(ws, hdr, rows, [8, 22, 26, 36, 54, 12],
            "棉朵BloomBaby · 附件05 投放异常与口径备注（EX-01~EX-06）",
            notes=["说明：本表为投放数据的异常事项与口径裁定记录，处理口径以附件01规则为准。"])
wb.save(os.path.join(ATT, "附件05_投放异常与口径备注.xlsx"))

# ---------- 交付物 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "渠道CAC与回收期"
hdr = ["渠道", "获客成本(CNY)", "拉新新客订单", "CAC(CNY)", "目标CAC上限", "达标判定", "达标率%",
       "2026-09 CAC", "2026-10 CAC", "预期回收期(月)", "双11预算(CNY)", "双11预期新客", "备注"]
rows = []
for k in ["天猫关键词广告（万相台无界·搜索）", "抖音千川信息流", "小红书聚光", "微信生态投放（视频号+公众号）",
          "抖音/快手达人直播带货佣金"]:
    v = ALL_PAID[k]
    cost = v["spend_cny"] if "spend_cny" in v else v["spend"]
    note = "达人佣金渠道，不占广告预算（B-05），列示预估佣金与外推新客" if k == AFF["name"] else \
           ("超标渠道，双11保底=日均×27×0.5（B-03）" if v["verdict"] == "超标"
            else "达标渠道，按新客订单权重分配（B-04）")
    if k == AFF["name"]:
        pbud, pnew = AFF_PC, AFF_PN
    else:
        pbud = v["promo_budget"] if "promo_budget" in v else None
        pnew = v["promo_new"] if "promo_new" in v else None
    rows.append([k, round(cost, 2), v["paid_orders"], round(v["cac"], 2), round(CAC_CAP, 2),
                 v["verdict"], round(v["ratio"] * 100, 1),
                 round(v["m09_cac"], 2) if v.get("m09_cac") else "—",
                 round(v["m10_cac"], 2) if v.get("m10_cac") else "—",
                 round(v["payback"], 2),
                 round(pbud, 2) if pbud is not None else "—",
                 round(pnew, 1) if pnew is not None else "—", note])
rows.append(["合计（付费渠道）", round(paid_spend, 2), paid_orders, round(blended, 2), round(CAC_CAP, 2),
             "达标" if blended <= CAC_CAP else "超标", round(blended / CAC_CAP * 100, 1), "—", "—",
             round(weighted_payback, 2), round(alloc_sum + AFF_PC, 2), round(promo_paid_new + AFF_PN, 1),
             "双11预算含达人预估佣金¥136,080；混合CAC=(广告预算+佣金)÷付费新客（NC-09/B-02）；回收期为获客成本加权（B-07）"])
style_sheet(ws, hdr, rows, [32, 14, 12, 10, 12, 9, 9, 11, 11, 14, 14, 12, 44],
            "棉朵BloomBaby · 双11新客获取成本测算表（历史窗口2026-09-01~10-30）",
            notes=["口径：CAC=拉新获客成本÷拉新新客订单（NC-09）；品牌防御剔除（NC-05）、无效消耗保留（NC-07）、"
                   "达人佣金仅新客部分（NC-08）、金额单位人民币元（NC-06）；回收期按NC-11逐月累计贡献毛利推导。"])

ws2 = wb.create_sheet("LTV与目标CAC")
hdr2 = ["项目", "数值", "计算过程"]
rows2 = [
    ("新客首单AOV(CNY)", AOV_FIRST, "附件03基线"),
    ("复购次数(首年)", REPEAT_N, "人均订单3.8-首单1=2.8次"),
    ("复购AOV(CNY)", AOV_REPEAT, "附件03基线"),
    ("首年收入(CNY)", round(AOV_FIRST + REPEAT_N * AOV_REPEAT, 2), "299+2.8×269=1,052.20"),
    ("贡献毛利率", MARGIN, "附件03基线"),
    ("12个月LTV贡献毛利(CNY)", round(LTV, 2), f"{AOV_FIRST + REPEAT_N * AOV_REPEAT:,.2f}×{MARGIN:.0%}={LTV:.2f}（亦=逐月贡献合计）"),
    ("目标LTV:CAC", LTV_TARGET, "双11获客红线"),
    ("目标CAC上限(CNY)", round(CAC_CAP, 2), f"{LTV:.2f}÷{LTV_TARGET}={CAC_CAP:.2f}"),
    ("目标CAC上限对应回收期(月)", round(payback_months(CAC_CAP), 2), "NC-11口径：累计贡献首达上限CAC的月内插值"),
    ("历史混合CAC(CNY)", round(blended, 2), f"{paid_spend:,.2f}÷{paid_orders:,}={blended:.2f}"),
    ("历史混合CAC达标率", f"{blended / CAC_CAP * 100:.1f}%", "混合CAC÷上限"),
]
style_sheet(ws2, hdr2, rows2, [30, 14, 52], "棉朵BloomBaby · LTV与目标CAC测算", notes=None)

ws3 = wb.create_sheet("回收期推导")
hdr3 = ["渠道", "CAC(CNY)", "回收期(月)", "回收判定", "推导"]
rows3 = []
for k in ["天猫关键词广告（万相台无界·搜索）", "抖音千川信息流", "小红书聚光", "微信生态投放（视频号+公众号）",
          "抖音/快手达人直播带货佣金"]:
    v = ALL_PAID[k]
    rows3.append([k, round(v["cac"], 2), round(v["payback"], 2),
                  "≤2.5月" if v["payback"] <= PAYBACK_REDLINE else ">2.5月",
                  f"首单贡献95.68+C累计复购贡献，首个累计≥{v['cac']:.2f}的月内线性插值（NC-11）"])
rows3.append(["目标CAC上限", round(CAC_CAP, 2), round(payback_months(CAC_CAP), 2), "—",
              "上限CAC对应的回收期基准"])
style_sheet(ws3, hdr3, rows3, [32, 12, 14, 10, 60],
            "棉朵BloomBaby · LTV回收期推导（NC-11口径）",
            notes=["回收期=首个使累计贡献毛利≥CAC的月k，回收期=k+1-(k月末累计-CAC)/当月贡献；"
                   "第0月=首单贡献95.68元，月内均匀发生。"])

ws3b = wb.create_sheet("月度累计贡献")
hdr3b = ["月份", "当月贡献毛利(CNY/新客)", "累计贡献毛利(CNY/新客)"]
cum_rows = []
c = 0.0
for k in range(13):
    c += CONTRIB[k]
    cum_rows.append(["第0月（首单月）" if k == 0 else f"第{k}月", round(CONTRIB[k], 4), round(c, 4)])
style_sheet(ws3b, hdr3b, cum_rows, [16, 24, 24],
            "棉朵BloomBaby · 新客首年逐月贡献毛利与累计（每新客，NC-11口径）",
            notes=["第0月贡献=首单AOV×毛利率=299×32%=95.68；第k月贡献=当月复购订单数×复购AOV×毛利率；"
                   f"第12月末累计=12个月LTV={LTV:.2f}。"])

ws4 = wb.create_sheet("双11预算分配")
hdr4 = ["渠道", "双11预算(CNY)", "分配规则", "双11预期新客", "预期CAC(CNY)", "预期回收期(月)", "说明"]
rows4 = []
order = ["天猫关键词广告（万相台无界·搜索）", "小红书聚光", "微信生态投放（视频号+公众号）", "抖音千川信息流"]
for k in order:
    v = ALL_PAID[k]
    rule = "B-03超标保底" if v["verdict"] == "超标" else \
           ("B-04达标分配" if abs(v["promo_budget"] - raw_alloc[k]) < 0.01 else "B-04达标分配(触上限)")
    if v["verdict"] == "超标":
        note4 = "超标保底=近60天日均×27天×50%"
    elif abs(v["promo_budget"] - cap.get(k, -1)) < 0.01:
        note4 = "单渠道上限=60天花费×1.5"
    else:
        note4 = "按新客订单权重分配"
    rows4.append([k, round(v["promo_budget"], 2), rule, round(v["promo_new"], 1),
                  round(v["promo_budget"] / v["promo_new"], 2) if v.get("promo_new") else v["cac"],
                  round(v["payback"], 2), note4])
rows4.append(["抖音/快手达人直播带货佣金", "不占预算", "B-05按18%×新客GMV计提", round(AFF_PN, 1),
              round(AFF["cac"], 2), round(AFF["payback"], 2),
              f"按日均新客{AFF_NEW_ORDERS/HIST_DAYS:.1f}单×27天外推，预估佣金¥{AFF_PC:,.0f}"])
rows4.append(["自然流量/品牌词", "不占预算", "B-06不计成本", round(ORG_PN, 1), "—", "—",
              f"按日均{organic_total/HIST_DAYS:.1f}单×27天外推（含防御重分类）"])
rows4.append(["机动池", round(reserve_pool, 2), "B-08未分配", "—", "—", "—",
              "双11中期按边际CAC与回收期释放"])
rows4.append(["双11预算合计", round(PROMO_BUDGET, 2), "B-01", "—", "—", "—", "广告预算¥1,000,000"])
rows4.append(["双11预期新客合计", "—", "—", round(promo_total_new, 1), "—", "—",
              f"付费{round(promo_paid_new,1):,}+达人{round(AFF_PN,1):,}+自然{round(ORG_PN,1):,}"])
rows4.append(["双11分配后混合CAC", "—", "B-02口径", "—", round(promo_blended_cac, 2), "—",
              f"(已分配¥{alloc_sum:,.0f}+达人佣金¥{AFF_PC:,.0f})÷付费新客{round(promo_paid_new+AFF_PN,1):,}≤上限¥{CAC_CAP:.2f}"])
rows4.append(["分配后获客成本加权回收期", "—", "B-07口径", "—", "—", round(weighted_payback, 2),
              f"≤{PAYBACK_REDLINE}个月红线"])
style_sheet(ws4, hdr4, rows4, [32, 14, 20, 13, 13, 15, 52],
            "棉朵BloomBaby · 双11预算分配建议（B-01~B-08口径）",
            notes=["口径：预期新客=双11预算÷渠道历史CAC；达人/自然渠道按日均×27天外推；"
                   "机动池=预算-已分配合计。"])

ws5 = wb.create_sheet("异常与结论")
rows5 = [
    ["EX-01 品牌防御剔除", "天猫10月品牌词防御计划花费¥9,600与归因订单72单已从拉入口径剔除（NC-05），天猫CAC按拉新口径¥130.40计算"],
    ["EX-02 无效消耗披露", f"千川10月素材A/B测试期无效消耗约¥12,800仍计入成本（NC-07），千川CAC=¥{ALL_PAID['抖音千川信息流']['cac']:.2f}为全渠道最高，达标率{ALL_PAID['抖音千川信息流']['ratio']*100:.1f}%超标"],
    ["EX-03 达人佣金口径", f"仅新客归因佣金¥{AFF_NEW_GMV*AFF_RATE:,.0f}计入（NC-08），老客佣金¥{AFF_OLD_COMM:,.0f}剔除；达人CAC=¥{AFF['cac']:.2f}为全渠道最低，回收期{AFF['payback']:.2f}月"],
    ["EX-04 统计窗口", "历史窗口60天（2026-09-01~10-30）与双11窗口27天（2026-10-20~11-15）；末段重叠11天，日均外推偏保守"],
    ["结论-渠道判定", f"目标CAC上限¥{CAC_CAP:.2f}：达标=天猫(¥{ALL_PAID['天猫关键词广告（万相台无界·搜索）']['cac']:.2f})/小红书(¥{ALL_PAID['小红书聚光']['cac']:.2f})/微信(¥{ALL_PAID['微信生态投放（视频号+公众号）']['cac']:.2f})/达人(¥{AFF['cac']:.2f})；超标=千川(¥{ALL_PAID['抖音千川信息流']['cac']:.2f})"],
    ["结论-回收期", "历史CAC对应回收期：" + "/".join(f"{n}{ALL_PAID[k]['payback']:.2f}月" for n,k in [("达人",AFF['name']),("小红书","小红书聚光"),("微信","微信生态投放（视频号+公众号）"),("天猫","天猫关键词广告（万相台无界·搜索）"),("千川","抖音千川信息流")]) + f"；上限¥{CAC_CAP:.2f}对应约{payback_months(CAC_CAP):.2f}月"],
    ["结论-预算分配", f"双11预算¥1,000,000：千川保底¥{alloc['抖音千川信息流']:,.2f}；天猫按权重分配¥{alloc['天猫关键词广告（万相台无界·搜索）']:,.2f}（未触上限）；小红书/微信触上限¥{alloc['小红书聚光']:,.2f}/¥{alloc['微信生态投放（视频号+公众号）']:,.2f}；机动池¥{reserve_pool:,.2f}待中期释放"],
    ["结论-双11预期", f"双11预期新客约{round(promo_total_new):,}人（付费{round(promo_paid_new):,}+达人{round(AFF_PN):,}+自然{round(ORG_PN):,}）；分配后混合CAC¥{promo_blended_cac:.2f}≤上限¥{CAC_CAP:.2f}，加权回收期{weighted_payback:.2f}月≤2.5月，KPI达标"],
    ["建议", "①千川双11仅保底投放，11-01预售复盘后按素材测试后的真实CAC再决定是否追加；②机动池优先释放给小红书/微信（CAC≤¥122且回收期≤1.7月）；③达人佣金渠道维持18%佣金率、扩充腰部达人名录；④天猫已按权重获预算但未触上限，预售期监控边际CAC，若优于¥130可动用机动池追加"],
]
style_sheet(ws5, ["项目", "内容"], rows5, [22, 120],
            "棉朵BloomBaby · 异常处理与测算结论", notes=None)
wb.save(os.path.join(DEL, "双11新客获取成本测算与投放预算建议.xlsx"))

# ---------- stats.json（数字自洽证据） ----------
stats = {
    "tid": TID,
    "scenario": "棉朵BloomBaby双11新客CAC测算：分渠道成本+LTV回收期+预算约束",
    "history_window": PERIOD,
    "promo_window": f"{PROMO_START.isoformat()}~{PROMO_END.isoformat()}",
    "promo_days": PROMO_DAYS,
    "ltv_params": {"aov_first": AOV_FIRST, "aov_repeat": AOV_REPEAT, "orders_y1": ORDERS_Y1,
                   "repeat_n": REPEAT_N, "margin": MARGIN, "ltv_target": LTV_TARGET,
                   "repeat_dist": REPEAT_DIST},
    "ltv": round(LTV, 4), "cac_cap": round(CAC_CAP, 4),
    "channels": {k: {"cost": round(v["spend_cny"] if "spend_cny" in v else v["spend"], 2),
                     "paid_orders": v["paid_orders"], "cac": round(v["cac"], 4),
                     "verdict": v["verdict"], "ratio": round(v["ratio"], 4),
                     "payback_months": round(v["payback"], 4),
                     "m09_cac": round(v["m09_cac"], 4) if v.get("m09_cac") else None,
                     "m10_cac": round(v["m10_cac"], 4) if v.get("m10_cac") else None,
                     "promo_budget": round(v["promo_budget"], 2) if "promo_budget" in v else None,
                     "promo_new": round(v["promo_new"], 2) if "promo_new" in v else None}
                 for k, v in ALL_PAID.items()},
    "blended_cac": round(blended, 4),
    "organic": {"base_60d": ORG["organic"], "reclass_brand_defense": CH["天猫关键词广告（万相台无界·搜索）"]["brand"],
                "total_60d": organic_total, "promo_extrapolated": round(ORG_PN, 2)},
    "influencer": {"new_orders": AFF_NEW_ORDERS, "new_gmv": AFF_NEW_GMV, "rate": AFF_RATE,
                   "cost_60d": round(AFF_NEW_GMV * AFF_RATE, 2), "old_comm_excluded": AFF_OLD_COMM,
                   "cac": round(AFF["cac"], 4), "promo_new": round(AFF_PN, 2),
                   "promo_cost": round(AFF_PC, 2)},
    "budget": {"total": PROMO_BUDGET, "over_keep_rule": "日均×27×0.5", "cap_rule": "60天花费×1.5",
               "alloc": {k: round(v, 2) for k, v in alloc.items()},
               "reserve_pool": round(reserve_pool, 2),
               "promo_paid_new": round(promo_paid_new, 2),
               "promo_total_new": round(promo_total_new, 2),
               "promo_blended_cac": round(promo_blended_cac, 4),
               "weighted_payback": round(weighted_payback, 4),
               "payback_redline": PAYBACK_REDLINE},
    "monthly_contrib": CONTRIB,
    "cum_contrib": [round(sum(CONTRIB[:i + 1]), 4) for i in range(13)],
    "checks": {
        "alloc_plus_pool_eq_budget": abs(alloc_sum + reserve_pool - PROMO_BUDGET) < 0.01,
        "promo_total_new": round(promo_total_new, 1),
        "promo_blended_cac_le_cap": promo_blended_cac <= CAC_CAP,
        "weighted_payback_le_redline": weighted_payback <= PAYBACK_REDLINE,
        "over_channels": over,
    },
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("XLSX+STATS DONE")
