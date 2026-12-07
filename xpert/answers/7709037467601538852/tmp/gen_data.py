#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467601538852 店铺经营计划工作流 > 制定店铺活动日历
场景：棉朵BloomBaby 2026 全年大促日历。38/618/双11/双12平台档期必排，
母婴节点候选活动经折扣合规、渠道级冲突消解与预算效率贪心筛选。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从输入参数重算。
"""
import calendar
import json
import os
import sys
from datetime import date, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl  # noqa: E402
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

TID = "7709037467601538852"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

YEAR = 2026
PLAN_DATE = "2025-12-20"
BUDGET_CAP = 2_700_000.0
MIN_IDLE_DAYS = 4
CHANNELS = [
    dict(code="TM", name="天猫旗舰店", typ="平台电商", uv25=8_000_000, cr25=0.050, aov25=80.0, tg=0.08, cg=0.02, ag=0.01),
    dict(code="JD", name="京东自营店", typ="平台电商", uv25=5_000_000, cr25=0.050, aov25=96.0, tg=0.10, cg=0.01, ag=0.02),
    dict(code="DY", name="抖音电商店", typ="内容电商", uv25=12_000_000, cr25=0.030, aov25=50.0, tg=0.18, cg=0.03, ag=0.01),
    dict(code="WX", name="私域小程序店", typ="私域电商", uv25=1_500_000, cr25=0.060, aov25=100.0, tg=0.12, cg=0.04, ag=0.02),
    dict(code="RTL", name="线下直营门店", typ="线下零售", uv25=1_000_000, cr25=0.100, aov25=140.0, tg=0.05, cg=0.02, ag=0.01),
]
CH = {c["code"]: c for c in CHANNELS}
CH_CODES = tuple(c["code"] for c in CHANNELS)
SEASON = [
    (1, 0.98, "春节囤货前置"), (2, 0.78, "春节后消费回落"),
    (3, 0.96, "春季新生儿护理需求"), (4, 0.86, "春季消费间隙"),
    (5, 0.92, "母亲节礼赠与夏季前置"), (6, 1.18, "夏季洗护与年中消费高峰"),
    (7, 0.82, "盛夏消费淡季"), (8, 0.88, "开学季前置"),
    (9, 0.94, "新学期营养补给"), (10, 0.98, "秋季转季与冬季囤货前置"),
    (11, 1.36, "冬季囤货与年末消费高峰"), (12, 1.34, "冬季护理与年末礼赠"),
]
PLATFORM = [
    dict(id="PF-01", name="天猫38焕新节", node="38大促", ch="TM", s=date(2026, 3, 5), e=date(2026, 3, 8), uplift=0.85, rate=0.042, fixed=25000, cap=0.25),
    dict(id="PF-02", name="京东38母婴节", node="38大促", ch="JD", s=date(2026, 3, 4), e=date(2026, 3, 8), uplift=0.70, rate=0.038, fixed=18000, cap=0.25),
    dict(id="PF-03", name="抖音38好物节", node="38大促", ch="DY", s=date(2026, 3, 3), e=date(2026, 3, 8), uplift=0.65, rate=0.050, fixed=15000, cap=0.25),
    dict(id="PF-04", name="天猫618理想生活季", node="618大促", ch="TM", s=date(2026, 5, 31), e=date(2026, 6, 20), uplift=1.30, rate=0.052, fixed=80000, cap=0.30),
    dict(id="PF-05", name="京东618店庆季", node="618大促", ch="JD", s=date(2026, 5, 31), e=date(2026, 6, 18), uplift=1.20, rate=0.048, fixed=65000, cap=0.30),
    dict(id="PF-06", name="抖音618好物节", node="618大促", ch="DY", s=date(2026, 6, 1), e=date(2026, 6, 18), uplift=1.10, rate=0.056, fixed=55000, cap=0.30),
    dict(id="PF-07", name="天猫双11全球狂欢季", node="双11大促", ch="TM", s=date(2026, 10, 24), e=date(2026, 11, 11), uplift=1.70, rate=0.060, fixed=120000, cap=0.30),
    dict(id="PF-08", name="京东双11全球好物节", node="双11大促", ch="JD", s=date(2026, 10, 24), e=date(2026, 11, 11), uplift=1.60, rate=0.054, fixed=100000, cap=0.30),
    dict(id="PF-09", name="抖音双11好物节", node="双11大促", ch="DY", s=date(2026, 10, 25), e=date(2026, 11, 11), uplift=1.50, rate=0.064, fixed=85000, cap=0.30),
    dict(id="PF-10", name="天猫双12年终盛典", node="双12大促", ch="TM", s=date(2026, 12, 8), e=date(2026, 12, 12), uplift=0.70, rate=0.040, fixed=30000, cap=0.25),
    dict(id="PF-11", name="京东双12暖暖节", node="双12大促", ch="JD", s=date(2026, 12, 8), e=date(2026, 12, 12), uplift=0.65, rate=0.037, fixed=25000, cap=0.25),
    dict(id="PF-12", name="抖音双12好物节", node="双12大促", ch="DY", s=date(2026, 12, 9), e=date(2026, 12, 12), uplift=0.60, rate=0.045, fixed=20000, cap=0.25),
]
CATEGORIES = [
    dict(cat="纸尿裤", role="引流", share=0.30, price=89, margin=0.18, max_disc=0.25, inv=90000, core=18, backup=26, note="高频刚需，承担新客获取与囤货转化"),
    dict(cat="奶粉", role="利润", share=0.24, price=228, margin=0.28, max_disc=0.20, inv=25000, core=12, backup=15, note="高客单刚需，价格纪律优先"),
    dict(cat="辅食", role="利润", share=0.14, price=59, margin=0.32, max_disc=0.25, inv=55000, core=22, backup=28, note="复购高，适合组合装与营养节点"),
    dict(cat="洗护", role="利润", share=0.10, price=69, margin=0.38, max_disc=0.25, inv=40000, core=16, backup=22, note="毛利最高，承担利润修复"),
    dict(cat="玩具", role="形象", share=0.12, price=129, margin=0.35, max_disc=0.25, inv=28000, core=20, backup=24, note="礼赠与儿童节心智，提升品牌调性"),
    dict(cat="出行装备", role="形象", share=0.07, price=399, margin=0.30, max_disc=0.20, inv=5500, core=8, backup=10, note="高客单耐用品，控制折扣宽度"),
    dict(cat="清仓混合", role="清仓", share=0.03, price=49, margin=0.12, max_disc=0.35, inv=32000, core=10, backup=18, note="尾货出清，允许深折但须隔离SKU池"),
]
CAT = {c["cat"]: c for c in CATEGORIES}
CANDIDATES = [
    dict(id="BR-01", name="年货节囤货节", node="春节囤货", s=date(2026, 1, 10), e=date(2026, 1, 18), chs=CH_CODES, cat="纸尿裤", disc=0.20, uplift=0.55, rate=0.035, fixed=18000, pri=2, goal="春节前纸尿裤与礼盒囤货"),
    dict(id="BR-02", name="春季新生儿护理节", node="新生儿护理", s=date(2026, 3, 12), e=date(2026, 3, 16), chs=CH_CODES, cat="洗护", disc=0.18, uplift=0.42, rate=0.030, fixed=10000, pri=4, goal="新生儿洗护春季拉新"),
    dict(id="BR-03", name="奶粉会员日", node="会员运营", s=date(2026, 4, 15), e=date(2026, 4, 17), chs=("TM", "JD", "WX", "RTL"), cat="奶粉", disc=0.15, uplift=0.35, rate=0.028, fixed=8000, pri=5, goal="奶粉会员复购"),
    dict(id="BR-04", name="母亲节礼遇季", node="母亲节", s=date(2026, 5, 8), e=date(2026, 5, 10), chs=CH_CODES, cat="玩具", disc=0.20, uplift=0.38, rate=0.030, fixed=9000, pri=6, goal="母亲节礼赠"),
    dict(id="BR-05", name="六一儿童节玩具节", node="六一儿童节", s=date(2026, 5, 28), e=date(2026, 6, 1), chs=CH_CODES, cat="玩具", disc=0.22, uplift=0.65, rate=0.038, fixed=12000, pri=1, goal="儿童节玩具心智"),
    dict(id="BR-06", name="夏季洗护清凉节", node="夏季洗护", s=date(2026, 7, 10), e=date(2026, 7, 14), chs=CH_CODES, cat="洗护", disc=0.20, uplift=0.40, rate=0.029, fixed=9000, pri=7, goal="夏季洗护利润修复"),
    dict(id="BR-07", name="母婴大赏新品首发", node="新品首发", s=date(2026, 8, 20), e=date(2026, 8, 24), chs=CH_CODES, cat="出行装备", disc=0.28, uplift=0.45, rate=0.032, fixed=15000, pri=3, goal="新品形象与测评种草"),
    dict(id="BR-08", name="开学季出行装备节", node="开学季", s=date(2026, 8, 28), e=date(2026, 9, 2), chs=("TM", "JD", "DY"), cat="出行装备", disc=0.18, uplift=0.36, rate=0.028, fixed=10000, pri=4, goal="开学出行装备"),
    dict(id="BR-09", name="新学期辅食营养节", node="新学期营养", s=date(2026, 9, 1), e=date(2026, 9, 5), chs=CH_CODES, cat="辅食", disc=0.20, uplift=0.34, rate=0.026, fixed=8000, pri=6, goal="新学期辅食营养补给"),
    dict(id="BR-10", name="双11会员预售锁客", node="双11预售", s=date(2026, 10, 16), e=date(2026, 10, 20), chs=CH_CODES, cat="纸尿裤", disc=0.18, uplift=0.32, rate=0.027, fixed=12000, pri=2, goal="双11前会员锁客"),
    dict(id="BR-11", name="感恩节亲子节", node="感恩节", s=date(2026, 11, 26), e=date(2026, 11, 29), chs=CH_CODES, cat="玩具", disc=0.18, uplift=0.30, rate=0.025, fixed=7000, pri=9, goal="感恩节亲子礼赠"),
    dict(id="BR-12", name="年末清仓节", node="年末清仓", s=date(2026, 12, 18), e=date(2026, 12, 22), chs=CH_CODES, cat="清仓混合", disc=0.32, uplift=0.42, rate=0.030, fixed=10000, pri=5, goal="年末尾货出清"),
    dict(id="BR-13", name="六一返场亲子直播", node="六一返场", s=date(2026, 6, 3), e=date(2026, 6, 5), chs=("WX", "RTL"), cat="玩具", disc=0.20, uplift=0.28, rate=0.024, fixed=5000, pri=8, goal="儿童节私域与门店返场"),
]
RULES = [
    ("R-01", "日历周期为2026-01-01~2026-12-31；附件01的12个平台活动×渠道行全部必排，日期不得修改。"),
    ("R-02", "同一渠道任意两个活动不得重叠；不重叠时，两活动之间的非活动自然日必须≥4天。间隔=后一开始日期−前一结束日期−1。冲突按渠道剔除，不取消整个候选活动。"),
    ("R-03", "冲突消解先于预算筛选。平台活动先占位；自营候选按优先级升序、同优先级按编码升序占位。后续预算未入选不复活已被剔除渠道。"),
    ("R-04", "自营活动建议折扣不得超过25%与主品类折扣上限的较低值；清仓混合类可走清仓例外，上限35%。违规候选整活动取消且不进入测算。"),
    ("R-05", "2025年GMV=UV×转化率×客单价。2026年无促销基线=2025年GMV×(1+流量增速)×(1+转化率增速)×(1+客单价增速)。月度基线=年度基线×季节指数÷12；季节指数合计必须=12。日基线=月基线÷当月天数。"),
    ("R-06", "窗口基线GMV按天求和。预期活动GMV=窗口基线×(1+uplift)；GMV增量=预期−基线；变动预算=预期GMV×预算费率。平台固定资源费按行计入；自营固定成本在存活渠道间等额分摊，候选合计只计一次。跨月活动的行预算按每日预期GMV占比分摊至月份。"),
    ("R-07", "预算效率=GMV增量÷活动预算。平台预算先行锁定；自营候选按效率降序贪心，若当前候选预算超过剩余额度则跳过并继续检查后续候选，不做渠道级二次拆分。年度活动预算上限为CNY 2,700,000。"),
    ("R-08", "2026年转化率=2025年转化率×(1+转化率增速)；2026年客单价=2025年客单价×(1+客单价增速)。增量UV=GMV增量÷(2026转化率×2026客单价)；UV成本=活动预算÷增量UV。"),
    ("R-09", "平台全品类活动增量按年度品类目标占比分摊，仅用于货品贡献与备货勾稽；自营活动增量100%归入其主品类。销量=品类增量GMV÷品类均价；售罄率=销量÷活动可售库存。"),
    ("R-10", "金额口径为CNY。交付物须列示全部候选（含取消与未入选），合计行只含平台必排与最终入选自营活动。"),
]


def r2(x): return round(float(x) + 1e-9, 2)
def r4(x): return round(float(x) + 1e-9, 4)
def ds(d): return d.isoformat()
def days(s, e): return (e - s).days + 1
def dim(month): return calendar.monthrange(YEAR, month)[1]


for c in CHANNELS:
    c["gmv25"] = c["uv25"] * c["cr25"] * c["aov25"]
    c["growth"] = (1 + c["tg"]) * (1 + c["cg"]) * (1 + c["ag"])
    c["gmv26"] = c["gmv25"] * c["growth"]
    c["cr26"] = c["cr25"] * (1 + c["cg"])
    c["aov26"] = c["aov25"] * (1 + c["ag"])

MONTHLY = {c["code"]: {m: c["gmv26"] * idx / 12 for m, idx, _ in SEASON} for c in CHANNELS}


def daily_base(ch, d):
    return MONTHLY[ch][d.month] / dim(d.month)


def window_base(ch, s, e):
    total, cur = 0.0, s
    while cur <= e:
        total += daily_base(ch, cur)
        cur += timedelta(days=1)
    return total


def month_parts(ch, s, e, uplift):
    out = {}
    cur = s
    while cur <= e:
        b = daily_base(ch, cur)
        ex = b * (1 + uplift)
        slot = out.setdefault(cur.month, dict(base=0.0, expected=0.0, inc=0.0))
        slot["base"] += b
        slot["expected"] += ex
        slot["inc"] += ex - b
        cur += timedelta(days=1)
    return out


def inc_uv(ch, inc):
    c = CH[ch]
    return inc / (c["cr26"] * c["aov26"])


def idle_gap(end1, start2):
    return (start2 - end1).days - 1


def conflict_info(s1, e1, s2, e2):
    if s1 <= e2 and s2 <= e1:
        overlap = (min(e1, e2) - max(s1, s2)).days + 1
        return True, "重叠", overlap
    if e1 < s2:
        gap = idle_gap(e1, s2)
    else:
        gap = idle_gap(e2, s1)
    return gap < MIN_IDLE_DAYS, "间隔不足", gap


def calc_row(kind, obj, ch, fixed_alloc):
    base = window_base(ch, obj["s"], obj["e"])
    expected = base * (1 + obj["uplift"])
    inc = expected - base
    variable = expected * obj["rate"]
    budget = variable + fixed_alloc
    uv = inc_uv(ch, inc)
    return dict(kind=kind, id=obj["id"], name=obj["name"], ch=ch, s=obj["s"], e=obj["e"], days=days(obj["s"], obj["e"]),
                cat=obj.get("cat", "全品类"), node=obj.get("node", ""), disc=obj.get("disc", obj.get("cap", 0)), uplift=obj["uplift"], rate=obj["rate"],
                base=base, expected=expected, inc=inc, variable=variable, fixed_alloc=fixed_alloc, budget=budget,
                roi=inc / budget if budget else 0, inc_uv=uv, uv_cost=budget / uv if uv else 0)


PLATFORM_ROWS = [calc_row("平台必排", p, p["ch"], p["fixed"]) for p in PLATFORM]
PLATFORM_TOTAL = {k: sum(r[k] for r in PLATFORM_ROWS) for k in ("base", "expected", "inc", "budget", "inc_uv")}


def self_cap(cat):
    c = CAT[cat]
    return c["max_disc"] if cat == "清仓混合" else min(0.25, c["max_disc"])


occupied = {c: sorted([(p["s"], p["e"], p["id"], p["name"]) for p in PLATFORM if p["ch"] == c]) for c in CH_CODES}
CANDIDATE_RESULTS = []
CONFLICTS = []
for cand in sorted(CANDIDATES, key=lambda x: (x["pri"], x["id"])):
    cap = self_cap(cand["cat"])
    base_res = dict(cand=cand, cap=cap, survive=[], rows=[], conflicts=[], status="", reason="")
    if cand["disc"] > cap:
        base_res.update(status="合规取消", reason=f"建议折扣{cand['disc']:.0%}>{cap:.0%}上限")
        CANDIDATE_RESULTS.append(base_res)
        continue
    for ch in cand["chs"]:
        hit = None
        for os_, oe, oid, oname in sorted(occupied[ch]):
            bad, typ, val = conflict_info(cand["s"], cand["e"], os_, oe)
            if bad:
                hit = dict(ch=ch, other_id=oid, other_name=oname, other_s=os_, other_e=oe, typ=typ, val=val)
                break
        if hit:
            hit.update(cid=cand["id"], cname=cand["name"], cs=cand["s"], ce=cand["e"])
            base_res["conflicts"].append(hit)
            CONFLICTS.append(hit)
        else:
            base_res["survive"].append(ch)
    if not base_res["survive"]:
        base_res.update(status="冲突取消", reason="全部适用渠道均被剔除")
        CANDIDATE_RESULTS.append(base_res)
        continue
    for ch in base_res["survive"]:
        occupied[ch].append((cand["s"], cand["e"], cand["id"], cand["name"]))
    alloc = cand["fixed"] / len(base_res["survive"])
    base_res["rows"] = [calc_row("自营候选", cand, ch, alloc) for ch in base_res["survive"]]
    base_res["status"] = "进入预算筛选"
    CANDIDATE_RESULTS.append(base_res)

for res in CANDIDATE_RESULTS:
    rows = res["rows"]
    res["base"] = sum(r["base"] for r in rows)
    res["expected"] = sum(r["expected"] for r in rows)
    res["inc"] = sum(r["inc"] for r in rows)
    res["budget"] = sum(r["budget"] for r in rows)
    res["inc_uv"] = sum(r["inc_uv"] for r in rows)
    res["roi"] = res["inc"] / res["budget"] if res["budget"] else 0

remaining0 = BUDGET_CAP - PLATFORM_TOTAL["budget"]
used_self = 0.0
ranked = sorted([r for r in CANDIDATE_RESULTS if r["rows"]], key=lambda x: (-x["roi"], x["cand"]["id"]))
for rank, res in enumerate(ranked, 1):
    before = remaining0 - used_self
    take = res["budget"] <= before + 1e-7
    res["rank"] = rank
    res["remaining_before"] = before
    res["selected"] = take
    if take:
        used_self += res["budget"]
    res["remaining_after"] = remaining0 - used_self
    res["decision"] = "入选" if take else "预算未入选"
    if not take:
        res["reason"] = f"预算{res['budget']:.2f}>剩余额度{before:.2f}"
for res in CANDIDATE_RESULTS:
    if not res["rows"] and not res.get("decision"):
        res["decision"] = res["status"]

SELECTED = [r for r in ranked if r["selected"]]
SELECTED_ROWS = [row for res in SELECTED for row in res["rows"]]
CAL_ROWS = sorted(PLATFORM_ROWS + SELECTED_ROWS, key=lambda r: (r["s"], r["ch"], r["id"]))
SELF_TOTAL = {k: sum(r[k] for r in SELECTED_ROWS) for k in ("base", "expected", "inc", "budget", "inc_uv")}
GRAND = {k: PLATFORM_TOTAL[k] + SELF_TOTAL[k] for k in SELF_TOTAL}

MONTH_SUM = []
for m, idx, why in SEASON:
    base = sum(MONTHLY[c][m] for c in CH_CODES)
    rec = dict(month=m, season_index=idx, reason=why, base=base, inc=0.0, budget=0.0)
    MONTH_SUM.append(rec)
for row in CAL_ROWS:
    parts = month_parts(row["ch"], row["s"], row["e"], row["uplift"])
    for m, p in parts.items():
        MONTH_SUM[m - 1]["inc"] += p["inc"]
        MONTH_SUM[m - 1]["budget"] += row["budget"] * (p["expected"] / row["expected"])
for rec in MONTH_SUM:
    rec["forecast"] = rec["base"] + rec["inc"]
    rec["promo_weight"] = rec["inc"] / rec["forecast"] if rec["forecast"] else 0
    rec["roi"] = rec["inc"] / rec["budget"] if rec["budget"] else 0

CAT_SUM = []
for cat in CATEGORIES:
    name = cat["cat"]
    plat_inc = PLATFORM_TOTAL["inc"] * cat["share"]
    plat_budget = PLATFORM_TOTAL["budget"] * cat["share"]
    self_inc = sum(r["inc"] for res in SELECTED if res["cand"]["cat"] == name for r in res["rows"])
    self_budget = sum(r["budget"] for res in SELECTED if res["cand"]["cat"] == name for r in res["rows"])
    inc = plat_inc + self_inc
    budget = plat_budget + self_budget
    units = inc / cat["price"]
    CAT_SUM.append(dict(cat=name, role=cat["role"], target_share=cat["share"], platform_inc=plat_inc, self_inc=self_inc,
                        inc=inc, inc_share=inc / GRAND["inc"], budget=budget, roi=inc / budget if budget else 0,
                        avg_price=cat["price"], units=units, inventory=cat["inv"], sellthrough=units / cat["inv"], margin=cat["margin"]))

# ---------- xlsx 输出辅助 ----------
def table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=3, column=j, value=h)
    style_header(ws, 3, len(headers))
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            ws.cell(row=i, column=j, value=v)
    autowidth(ws, widths)
    ws.freeze_panes = "A4"
    wrap_all(ws, 3)


def wb_new():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


def pct_cells(ws, cols, start=4):
    for row in ws.iter_rows(min_row=start):
        for c in cols:
            row[c - 1].number_format = "0.0%"


def money_cells(ws, cols, start=4):
    for row in ws.iter_rows(min_row=start):
        for c in cols:
            row[c - 1].number_format = "#,##0.00"

# 附件01
wb = wb_new()
ws = wb.create_sheet("平台大促日历")
rows = [[p["id"], p["name"], p["node"], p["ch"], CH[p["ch"]]["name"], ds(p["s"]), ds(p["e"]), days(p["s"], p["e"]), "否", "是",
         p["uplift"], p["rate"], p["fixed"], p["cap"], "全品类", "平台档期锁定"] for p in PLATFORM]
table(ws, "附件01｜2026平台大促与渠道约束", ["活动编码", "平台活动名称", "大促节点", "渠道", "渠道名称", "开始日期", "结束日期", "天数", "日期可改", "必排", "uplift", "预算费率", "固定资源费CNY", "渠道折扣上限", "覆盖品类", "备注"], rows,
      [12, 24, 12, 8, 16, 12, 12, 8, 9, 8, 10, 10, 14, 12, 12, 16])
pct_cells(ws, [11, 12, 14]); money_cells(ws, [13])
ws = wb.create_sheet("渠道约束")
rows = [[c["code"], c["name"], c["typ"], MIN_IDLE_DAYS, 0.25, "同渠道活动不重叠；平台档期优先", "私域/门店无平台大促时仍可排自营节点"] for c in CHANNELS]
table(ws, "渠道基础约束", ["渠道", "渠道名称", "渠道类型", "最小间隔自然日", "自营常规折扣上限", "排期约束", "备注"], rows, [10, 18, 12, 14, 16, 34, 36])
pct_cells(ws, [5])
wb.save(os.path.join(ATT, "附件01_平台大促与渠道约束.xlsx"))
# 附件02
wb = wb_new()
ws = wb.create_sheet("候选活动")
rows = [[c["id"], c["name"], c["node"], ds(c["s"]), ds(c["e"]), days(c["s"], c["e"]), "/".join(c["chs"]), len(c["chs"]), c["cat"], c["disc"], c["uplift"], c["rate"], c["fixed"], c["pri"], c["goal"]] for c in CANDIDATES]
table(ws, "附件02｜自营母婴节点候选库", ["候选编码", "活动名称", "母婴节点", "开始日期", "结束日期", "天数", "适用渠道", "渠道数", "主品类", "建议折扣", "uplift", "预算费率", "固定成本CNY", "优先级", "业务目标"], rows,
      [11, 22, 14, 12, 12, 8, 22, 8, 12, 10, 10, 10, 13, 8, 28])
pct_cells(ws, [10, 11, 12]); money_cells(ws, [13])
ws = wb.create_sheet("活动渠道明细")
rows = [[c["id"], c["name"], ch, CH[ch]["name"], ds(c["s"]), ds(c["e"]), c["cat"], c["pri"]] for c in CANDIDATES for ch in c["chs"]]
table(ws, "候选活动×渠道明细", ["候选编码", "活动名称", "渠道", "渠道名称", "开始日期", "结束日期", "主品类", "优先级"], rows, [11, 22, 8, 16, 12, 12, 12, 8])
wb.save(os.path.join(ATT, "附件02_自营母婴节点候选库.xlsx"))
# 附件03
wb = wb_new()
ws = wb.create_sheet("年度分解链")
rows = [[c["code"], c["name"], c["uv25"], c["cr25"], c["aov25"], c["gmv25"], c["tg"], c["cg"], c["ag"], c["growth"], c["gmv26"], c["cr26"], c["aov26"], "GMV=UV×转化率×客单价"] for c in CHANNELS]
table(ws, "2025-2026经营基线分解链", ["渠道", "渠道名称", "2025UV", "2025转化率", "2025客单价", "2025GMV", "流量增速", "转化率增速", "客单价增速", "综合增长系数", "2026无促销基线GMV", "2026转化率", "2026客单价", "勾稽公式"], rows,
      [8, 16, 13, 11, 11, 14, 10, 11, 11, 12, 18, 11, 11, 28])
pct_cells(ws, [4, 7, 8, 9, 12]); money_cells(ws, [5, 6, 11, 13])
ws = wb.create_sheet("季节指数")
rows = [[m, idx, why, dim(m)] for m, idx, why in SEASON] + [["合计", sum(x[1] for x in SEASON), "指数合计必须等于12", ""]]
table(ws, "2026月季节指数", ["月份", "季节指数", "依据", "当月天数"], rows, [8, 10, 34, 10])
ws = wb.create_sheet("月度基线")
rows = [[ch, CH[ch]["name"], m, MONTHLY[ch][m], dim(m), MONTHLY[ch][m] / dim(m)] for ch in CH_CODES for m in range(1, 13)]
table(ws, "渠道×月度无促销基线GMV", ["渠道", "渠道名称", "月份", "月度基线GMV", "当月天数", "日基线GMV"], rows, [8, 16, 8, 16, 10, 14])
money_cells(ws, [4, 6])
wb.save(os.path.join(ATT, "附件03_经营基线与流量转化客单.xlsx"))
# 附件04
wb = wb_new()
ws = wb.create_sheet("品类角色矩阵")
rows = [[c["cat"], c["role"], c["share"], c["price"], c["margin"], c["max_disc"], c["inv"], c["core"], c["backup"], c["note"]] for c in CATEGORIES]
table(ws, "附件04｜品类角色与货品结构", ["品类", "品类角色", "年度GMV目标占比", "品类均价CNY", "毛利率", "品类折扣上限", "活动可售库存件数", "核心SKU数", "备选SKU数", "角色说明"], rows,
      [12, 10, 15, 13, 10, 13, 16, 11, 11, 42])
pct_cells(ws, [3, 5, 6]); money_cells(ws, [4])
ws = wb.create_sheet("角色汇总")
role_rows = []
for role in ("引流", "利润", "形象", "清仓"):
    cs = [c for c in CATEGORIES if c["role"] == role]
    role_rows.append([role, "、".join(c["cat"] for c in cs), sum(c["share"] for c in cs), sum(c["inv"] for c in cs), sum(c["core"] for c in cs), sum(c["backup"] for c in cs)])
role_rows.append(["合计", "全部", sum(c["share"] for c in CATEGORIES), sum(c["inv"] for c in CATEGORIES), sum(c["core"] for c in CATEGORIES), sum(c["backup"] for c in CATEGORIES)])
table(ws, "品类角色汇总勾稽", ["品类角色", "覆盖品类", "年度GMV目标占比", "活动可售库存", "核心SKU数", "备选SKU数"], role_rows, [10, 28, 15, 15, 11, 11])
pct_cells(ws, [3])
ws = wb.create_sheet("活动品类映射")
rows = [["平台大促", "全品类", "按年度GMV目标占比分摊增量用于备货勾稽", "不改动平台活动归属"]] + [[c["id"], c["cat"], "自营活动100%归主品类", CAT[c["cat"]]["role"]] for c in CANDIDATES]
table(ws, "活动-品类映射规则", ["活动编码", "品类", "分摊口径", "品类角色/备注"], rows, [14, 12, 42, 26])
wb.save(os.path.join(ATT, "附件04_品类角色与货品结构.xlsx"))
# 附件05
wb = wb_new()
ws = wb.create_sheet("规则集")
table(ws, "附件05｜排期冲突与预算规则", ["规则编码", "规则原文"], [[a, b] for a, b in RULES], [10, 118])
ws = wb.create_sheet("参数表")
rows = [["日历年度", YEAR, "排期基准日", PLAN_DATE], ["预算上限CNY", BUDGET_CAP, "最小间隔自然日", MIN_IDLE_DAYS], ["币种", "CNY", "冲突粒度", "活动×渠道"], ["筛选方法", "效率降序贪心", "预算顺序", "平台必排优先"]]
table(ws, "关键参数", ["参数", "值", "参数", "值"], rows, [18, 24, 18, 24])
money_cells(ws, [2])
wb.save(os.path.join(ATT, "附件05_排期冲突与预算规则.xlsx"))

# 交付物
wb = wb_new()
ws = wb.create_sheet("年度活动日历总表")
cal_rows = []
for i, r in enumerate(CAL_ROWS, 1):
    cal_rows.append([i, r["kind"], r["id"], r["name"], r["node"], r["cat"], r["ch"], CH[r["ch"]]["name"], ds(r["s"]), ds(r["e"]), r["days"], r["disc"], r["uplift"], r["base"], r["expected"], r["inc"], r["variable"], r["fixed_alloc"], r["budget"], r["roi"], r["inc_uv"], r["uv_cost"], "排入"])
cal_rows.append(["合计", "", "", "", "", "", "", "", "", "", sum(r["days"] for r in CAL_ROWS), "", "", sum(r["base"] for r in CAL_ROWS), sum(r["expected"] for r in CAL_ROWS), sum(r["inc"] for r in CAL_ROWS), sum(r["variable"] for r in CAL_ROWS), sum(r["fixed_alloc"] for r in CAL_ROWS), sum(r["budget"] for r in CAL_ROWS), GRAND["inc"] / GRAND["budget"], GRAND["inc_uv"], GRAND["budget"] / GRAND["inc_uv"], "仅平台必排+入选自营"])
table(ws, "2026全年大促活动日历总表（平台必排+入选自营）", ["序号", "类型", "活动编码", "活动名称", "节点", "品类", "渠道", "渠道名称", "开始日期", "结束日期", "天数", "折扣", "uplift", "窗口基线GMV", "预期活动GMV", "GMV增量", "变动预算", "固定成本分摊", "活动预算", "预算效率", "增量UV", "UV成本", "排期结论"], cal_rows,
      [7, 10, 11, 24, 12, 11, 8, 15, 12, 12, 8, 9, 9, 15, 15, 15, 13, 14, 13, 10, 12, 10, 14])
pct_cells(ws, [12, 13]); money_cells(ws, [14, 15, 16, 17, 18, 19, 22])
ws = wb.create_sheet("候选测算与筛选")
rows = []
for res in sorted(CANDIDATE_RESULTS, key=lambda x: x["cand"]["id"]):
    c = res["cand"]
    rows.append([c["id"], c["name"], c["pri"], c["cat"], ds(c["s"]), ds(c["e"]), "/".join(c["chs"]), "/".join(res["survive"]) or "无", res["cap"], res["status"], res.get("rank", ""), res["base"], res["expected"], res["inc"], res["budget"], res["roi"], res.get("remaining_before", ""), res.get("remaining_after", ""), res["decision"], res["reason"] or ""])
table(ws, "自营候选测算、冲突与预算筛选", ["候选编码", "活动名称", "优先级", "主品类", "开始日期", "结束日期", "适用渠道", "冲突后存活渠道", "折扣上限", "过程状态", "效率排名", "窗口基线GMV", "预期活动GMV", "GMV增量", "活动预算", "预算效率", "筛选前剩余额度", "筛选后剩余额度", "最终结论", "原因"], rows,
      [11, 22, 8, 11, 12, 12, 22, 22, 10, 14, 9, 15, 15, 15, 13, 10, 15, 15, 12, 32])
pct_cells(ws, [9]); money_cells(ws, [12, 13, 14, 15, 17, 18])
ws = wb.create_sheet("冲突消解台账")
rows = []
for x in CONFLICTS:
    rows.append([x["cid"], x["cname"], x["ch"], CH[x["ch"]]["name"], ds(x["cs"]), ds(x["ce"]), x["other_id"], x["other_name"], ds(x["other_s"]), ds(x["other_e"]), x["typ"], x["val"], MIN_IDLE_DAYS, "剔除该渠道，保留其他存活渠道"])
table(ws, "渠道级冲突消解台账", ["候选编码", "候选活动", "渠道", "渠道名称", "候选开始", "候选结束", "冲突对象", "冲突活动", "对象开始", "对象结束", "冲突类型", "重叠/间隔天数", "最小间隔", "处置"], rows,
      [11, 22, 8, 15, 12, 12, 11, 22, 12, 12, 11, 14, 10, 32])
ws = wb.create_sheet("月度GMV预算汇总")
rows = [[r["month"], r["season_index"], r["base"], r["inc"], r["forecast"], r["promo_weight"], r["budget"], r["roi"], r["reason"]] for r in MONTH_SUM]
rows.append(["合计", sum(x[1] for x in SEASON), sum(r["base"] for r in MONTH_SUM), sum(r["inc"] for r in MONTH_SUM), sum(r["forecast"] for r in MONTH_SUM), sum(r["inc"] for r in MONTH_SUM) / sum(r["forecast"] for r in MONTH_SUM), sum(r["budget"] for r in MONTH_SUM), sum(r["inc"] for r in MONTH_SUM) / sum(r["budget"] for r in MONTH_SUM), "月度增量合计=日历增量合计"])
table(ws, "月度GMV、增量、预算与大促权重", ["月份", "季节指数", "月度无促销基线GMV", "活动增量GMV", "月度预测GMV", "大促权重", "活动预算", "月度ROI", "季节依据"], rows,
      [8, 10, 18, 15, 16, 11, 13, 10, 30])
pct_cells(ws, [6]); money_cells(ws, [3, 4, 5, 7])
ws = wb.create_sheet("品类贡献与库存")
rows = [[c["cat"], c["role"], c["target_share"], c["platform_inc"], c["self_inc"], c["inc"], c["inc_share"], c["budget"], c["roi"], c["avg_price"], c["units"], c["inventory"], c["sellthrough"], c["margin"]] for c in CAT_SUM]
rows.append(["合计", "", sum(c["target_share"] for c in CAT_SUM), sum(c["platform_inc"] for c in CAT_SUM), sum(c["self_inc"] for c in CAT_SUM), sum(c["inc"] for c in CAT_SUM), sum(c["inc_share"] for c in CAT_SUM), sum(c["budget"] for c in CAT_SUM), sum(c["inc"] for c in CAT_SUM) / sum(c["budget"] for c in CAT_SUM), "", sum(c["units"] for c in CAT_SUM), sum(c["inventory"] for c in CAT_SUM), sum(c["units"] for c in CAT_SUM) / sum(c["inventory"] for c in CAT_SUM), ""])
table(ws, "品类角色贡献度与售罄率勾稽", ["品类", "角色", "目标占比", "平台分摊增量", "自营增量", "增量GMV合计", "增量贡献占比", "分摊预算", "品类ROI", "均价", "折算销量", "活动可售库存", "售罄率", "毛利率"], rows,
      [12, 9, 10, 15, 15, 15, 13, 13, 10, 9, 12, 14, 10, 10])
pct_cells(ws, [3, 7, 13, 14]); money_cells(ws, [4, 5, 6, 8, 10])
ws = wb.create_sheet("口径与勾稽")
checks = [
    ["GMV分解链", "2025GMV=UV×转化率×客单价；2026基线再乘流量/转化/客单三项增长系数", f"2025总GMV={sum(c['gmv25'] for c in CHANNELS):,.2f}；2026基线={sum(c['gmv26'] for c in CHANNELS):,.2f}"],
    ["季节指数", "季节指数合计=12；月度基线=年度基线×指数÷12", f"指数合计={sum(x[1] for x in SEASON):.2f}"],
    ["日历合计", "合计行只含12个平台行+最终入选自营渠道行", f"总表{len(CAL_ROWS)}行；平台12行+自营{len(SELECTED_ROWS)}行"],
    ["预算闭环", "年度活动预算≤CNY 2,700,000", f"总预算={GRAND['budget']:,.2f}；余量={BUDGET_CAP - GRAND['budget']:,.2f}"],
    ["效率闭环", "预算效率=GMV增量÷活动预算；UV成本=活动预算÷增量UV", f"整体效率={GRAND['inc'] / GRAND['budget']:.2f}；整体UV成本={GRAND['budget'] / GRAND['inc_uv']:.2f}"],
    ["品类勾稽", "品类增量贡献占比合计=100%；售罄率=折算销量÷活动可售库存", f"贡献占比合计={sum(c['inc_share'] for c in CAT_SUM):.2%}；整体售罄率={sum(c['units'] for c in CAT_SUM) / sum(c['inventory'] for c in CAT_SUM):.2%}"],
]
table(ws, "口径声明与勾稽检查", ["勾稽项", "口径", "结果"], checks, [14, 62, 58])
wb.save(os.path.join(DEL, "2026全年大促活动日历.xlsx"))

# stats.json
stats = {
    "tid": TID,
    "plan_date": PLAN_DATE,
    "year": YEAR,
    "currency": "CNY",
    "budget_cap": BUDGET_CAP,
    "min_idle_days": MIN_IDLE_DAYS,
    "baseline": {
        "gmv2025_total": r2(sum(c["gmv25"] for c in CHANNELS)),
        "gmv2026_total": r2(sum(c["gmv26"] for c in CHANNELS)),
        "season_index_sum": r4(sum(x[1] for x in SEASON)),
        "channels": {c["code"]: {"gmv2025": r2(c["gmv25"]), "growth": r4(c["growth"]), "gmv2026": r2(c["gmv26"]), "cr2026": r4(c["cr26"]), "aov2026": r2(c["aov26"])} for c in CHANNELS},
    },
    "platform": {
        "rows": len(PLATFORM_ROWS), "base": r2(PLATFORM_TOTAL["base"]), "expected": r2(PLATFORM_TOTAL["expected"]),
        "inc": r2(PLATFORM_TOTAL["inc"]), "budget": r2(PLATFORM_TOTAL["budget"]), "roi": r4(PLATFORM_TOTAL["inc"] / PLATFORM_TOTAL["budget"]),
        "inc_uv": r2(PLATFORM_TOTAL["inc_uv"]), "uv_cost": r2(PLATFORM_TOTAL["budget"] / PLATFORM_TOTAL["inc_uv"]),
    },
    "conflicts": {
        "drop_rows": len(CONFLICTS),
        "by_candidate": {cid: sum(1 for x in CONFLICTS if x["cid"] == cid) for cid in sorted(set(x["cid"] for x in CONFLICTS))},
        "details": [{k: (ds(v) if isinstance(v, date) else v) for k, v in x.items()} for x in CONFLICTS],
    },
    "candidates": [],
    "selection": {
        "initial_remaining_after_platform": r2(remaining0), "selected_ids": [r["cand"]["id"] for r in SELECTED],
        "selected_count": len(SELECTED), "selected_budget": r2(used_self), "selected_inc": r2(sum(r["inc"] for r in SELECTED)),
        "budget_total": r2(GRAND["budget"]), "budget_remaining": r2(BUDGET_CAP - GRAND["budget"]),
        "budget_unselected_ids": [r["cand"]["id"] for r in ranked if not r["selected"]],
        "compliance_cancel_ids": [r["cand"]["id"] for r in CANDIDATE_RESULTS if r["status"] == "合规取消"],
    },
    "calendar": {
        "platform_rows": len(PLATFORM_ROWS), "self_rows": len(SELECTED_ROWS), "total_rows": len(CAL_ROWS),
        "base": r2(GRAND["base"]), "expected": r2(GRAND["expected"]), "inc": r2(GRAND["inc"]), "budget": r2(GRAND["budget"]),
        "roi": r4(GRAND["inc"] / GRAND["budget"]), "inc_uv": r2(GRAND["inc_uv"]), "uv_cost": r2(GRAND["budget"] / GRAND["inc_uv"]),
    },
    "monthly": [{k: (r2(v) if isinstance(v, float) else v) for k, v in r.items()} for r in MONTH_SUM],
    "categories": [{k: (r2(v) if isinstance(v, float) else v) for k, v in c.items()} for c in CAT_SUM],
    "checks": {},
}
for res in sorted(CANDIDATE_RESULTS, key=lambda x: x["cand"]["id"]):
    c = res["cand"]
    stats["candidates"].append({
        "id": c["id"], "name": c["name"], "priority": c["pri"], "cat": c["cat"], "channels": list(c["chs"]),
        "survive": res["survive"], "dropped": [x["ch"] for x in res["conflicts"]], "discount_cap": r4(res["cap"]),
        "status": res["status"], "base": r2(res["base"]), "expected": r2(res["expected"]), "inc": r2(res["inc"]),
        "budget": r2(res["budget"]), "roi": r4(res["roi"]), "rank": res.get("rank"), "decision": res["decision"], "reason": res["reason"],
        "remaining_before": r2(res.get("remaining_before", 0)), "remaining_after": r2(res.get("remaining_after", 0)),
    })
stats["checks"] = {
    "gmv_chain_2025": all(abs(c["gmv25"] - c["uv25"] * c["cr25"] * c["aov25"]) < 0.01 for c in CHANNELS),
    "season_sum_is_12": abs(sum(x[1] for x in SEASON) - 12) < 1e-9,
    "category_target_share_sum": r4(sum(c["share"] for c in CATEGORIES)),
    "category_inc_share_sum": r4(sum(c["inc_share"] for c in CAT_SUM)),
    "monthly_inc_equals_calendar_inc": r2(abs(sum(r["inc"] for r in MONTH_SUM) - GRAND["inc"])),
    "monthly_budget_equals_calendar_budget": r2(abs(sum(r["budget"] for r in MONTH_SUM) - GRAND["budget"])),
    "budget_le_cap": GRAND["budget"] <= BUDGET_CAP,
    "candidate_rows_before_selection": sum(len(r["rows"]) for r in CANDIDATE_RESULTS),
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print(json.dumps({
    "tid": TID, "attachments": len(os.listdir(ATT)), "deliverable": os.listdir(DEL),
    "calendar_rows": len(CAL_ROWS), "selected": stats["selection"]["selected_ids"],
    "budget": stats["calendar"]["budget"], "inc": stats["calendar"]["inc"], "stats": os.path.join(TMP, "stats.json"),
}, ensure_ascii=False, indent=2))
