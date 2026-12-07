#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037476783066916 · 效果广告投放工作流 > 定义广告投放目标（P1，meta_hit=true）
场景：棉朵BloomBaby 纸尿裤新品 AS-01「云感柔纸尿裤」首发单品推广冷启动目标定义。
      新品无本品历史投放数据；目标锚定=类目基准+竞品首发对标+利润率倒推三口径；
      测品期→放量期→稳定期三阶段预算与 CPA 容忍度爬坡（1.25→1.12→1.00）；
      渠道×阶段 9 个投放单元反推订单/GMV/ROAS/点击/曝光，并完成目标类型与合规映射。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037476783066916"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
PLAN_DATE = "2026-02-18"
WINDOW = "2026-03-01~2026-04-30"
WINDOW_DAYS = 61
CURRENCY = "CNY"
TOTAL_BUDGET = 240000.0

PRODUCT = dict(
    sku="AS-01",
    name="云感柔纸尿裤",
    cat="纸尿裤/婴儿尿裤",
    positioning="高端超薄透气纸尿裤，新品首发单品",
    aov=109.0,
    gross_margin=0.58,
    platform_commission=0.05,
    fulfillment_aftersales=0.08,
    repeat_rate_90d=0.52,
    repeat_orders_per_repurchaser=1.55,
    retention_required=0.30,
    launch_inventory=6000,
)
FIRST_ORDER_CONTRIB_RATE = PRODUCT["gross_margin"] - PRODUCT["platform_commission"] - PRODUCT["fulfillment_aftersales"]
FIRST_ORDER_CONTRIB = PRODUCT["aov"] * FIRST_ORDER_CONTRIB_RATE
REPEAT_INCREMENT_CONTRIB = FIRST_ORDER_CONTRIB * PRODUCT["repeat_rate_90d"] * PRODUCT["repeat_orders_per_repurchaser"]
LTV_CONTRIB_90D = FIRST_ORDER_CONTRIB + REPEAT_INCREMENT_CONTRIB
STABLE_CPA_CAP_EXACT = LTV_CONTRIB_90D * (1.0 - PRODUCT["retention_required"])
FIRST_ORDER_BREAKEVEN_CPA = FIRST_ORDER_CONTRIB
FIRST_ORDER_BREAKEVEN_ROAS = PRODUCT["aov"] / FIRST_ORDER_BREAKEVEN_CPA

STAGES = [
    dict(key="S1", name="测品期", dates="2026-03-01~2026-03-14", days=14, share=0.25,
         tolerance=1.25, goal="冷启动学习验证", retention_floor=0.10,
         focus="验证素材/人群/价格带，形成可放量信号"),
    dict(key="S2", name="放量期", dates="2026-03-15~2026-04-04", days=21, share=0.45,
         tolerance=1.12, goal="拉新获客扩张", retention_floor=0.20,
         focus="放大优胜素材与人群包，控制CPA爬坡不超过容忍线"),
    dict(key="S3", name="稳定期", dates="2026-04-05~2026-04-30", days=26, share=0.30,
         tolerance=1.00, goal="销量转化与效率收口", retention_floor=0.30,
         focus="稳定转化效率，沉淀复购人群与会员召回资产"),
]
STAGE_ORDER = [s["name"] for s in STAGES]

CHANNELS = {
    "抖音电商": dict(
        ad_product="巨量千川（短视频+直播）", ctr=0.020, cvr=0.026, cpc=1.15, cat_aov=99.0,
        cold_fit=0.95, content_fit=0.96, conv_eff=0.68, comp_valid=0.90,
        role="内容种草与新品冷启动",
        audience="母婴兴趣/孕期育儿人群/竞品兴趣/宽人群探索",
        compliance="短视频与直播脚本预审；禁绝对化用语和医疗功效宣称",
    ),
    "天猫": dict(
        ad_product="直通车+引力魔方", ctr=0.012, cvr=0.040, cpc=2.10, cat_aov=99.0,
        cold_fit=0.76, content_fit=0.58, conv_eff=0.86, comp_valid=0.78,
        role="搜索承接与比价转化",
        audience="类目搜索词/纸尿裤关键词/店铺新客/加购未购",
        compliance="商品页功效表述须有检测依据；价格利益点须真实可核销",
    ),
    "京东": dict(
        ad_product="京东快车+购物触点", ctr=0.010, cvr=0.052, cpc=2.55, cat_aov=99.0,
        cold_fit=0.62, content_fit=0.45, conv_eff=0.95, comp_valid=0.66,
        role="高意向转化与品质背书",
        audience="纸尿裤类目高意向/PLUS母婴人群/品牌搜索与竞品词",
        compliance="质检报告与适用品类资质齐全；禁夸大专研/医护效果",
    ),
}
CHANNEL_ORDER = ["抖音电商", "天猫", "京东"]

ALLOC_WEIGHTS = {
    "测品期": dict(cold=0.45, content=0.25, conv=0.20, valid=0.10),
    "放量期": dict(cold=0.30, content=0.20, conv=0.35, valid=0.15),
    "稳定期": dict(cold=0.20, content=0.10, conv=0.50, valid=0.20),
}
MIN_CHANNEL_SHARE_IN_STAGE = 0.20
MAX_CHANNEL_SHARE_IN_STAGE = 0.45
COLD_START_COEF = 1.15
ANCHOR_WEIGHT_CATEGORY = 0.50
ANCHOR_WEIGHT_COMPETITOR = 0.50

# 竞品首发矩阵：竞品、渠道、首发30天花费CNY、首发30天订单、竞品AOV、首发月份、相关说明
COMPETITOR_ROWS = [
    dict(comp="竞品A·高端超薄纸尿裤", ch="抖音电商", spend=92000, orders=1518, aov=105.0, launch="2025-09", note="内容种草强、首发评价基数从0爬升"),
    dict(comp="竞品A·高端超薄纸尿裤", ch="天猫", spend=61000, orders=1065, aov=105.0, launch="2025-09", note="搜索承接稳定、价格带接近"),
    dict(comp="竞品A·高端超薄纸尿裤", ch="京东", spend=28000, orders=540, aov=105.0, launch="2025-09", note="高意向转化较好"),
    dict(comp="竞品B·中端柔护纸尿裤", ch="抖音电商", spend=74000, orders=1275, aov=96.0, launch="2025-06", note="价格偏低、性价比素材占比高"),
    dict(comp="竞品B·中端柔护纸尿裤", ch="天猫", spend=52000, orders=976, aov=96.0, launch="2025-06", note="搜索词竞争激烈"),
    dict(comp="竞品B·中端柔护纸尿裤", ch="京东", spend=35000, orders=716, aov=96.0, launch="2025-06", note="转化效率好但客单偏低"),
    dict(comp="竞品C·高端夜用纸尿裤", ch="抖音电商", spend=46000, orders=742, aov=118.0, launch="2025-11", note="高端夜用场景、内容教育成本高"),
    dict(comp="竞品C·高端夜用纸尿裤", ch="天猫", spend=39000, orders=665, aov=118.0, launch="2025-11", note="高端价格带、搜索转化较弱"),
    dict(comp="竞品C·高端夜用纸尿裤", ch="京东", spend=22000, orders=420, aov=118.0, launch="2025-11", note="高端人群匹配、样本量较小"),
]

# ============================================================
# 一、模型计算：锚定CPA、阶段容忍爬坡、预算分配、KPI漏斗
# ============================================================
def round_half_up(x: float, ndigits: int = 0) -> float:
    mul = 10 ** ndigits
    return math.floor(x * mul + 0.5 + 1e-9) / mul


def int_half_up(x: float) -> int:
    return int(math.floor(x + 0.5 + 1e-9))


def ceil_int(x: float) -> int:
    return int(math.ceil(x - 1e-9))


STABLE_CPA_CAP = round_half_up(STABLE_CPA_CAP_EXACT, 2)

# 竞品按渠道聚合：CPA=Σ首发花费/Σ首发订单；AOV=订单加权均价
COMP_AGG = {}
for ch in CHANNEL_ORDER:
    rows = [r for r in COMPETITOR_ROWS if r["ch"] == ch]
    spend = sum(r["spend"] for r in rows)
    orders = sum(r["orders"] for r in rows)
    aov = sum(r["orders"] * r["aov"] for r in rows) / orders
    COMP_AGG[ch] = dict(spend=spend, orders=orders, cpa=spend / orders, aov=aov)

ANCHORS = {}
for ch in CHANNEL_ORDER:
    c = CHANNELS[ch]
    cat_cpa = c["cpc"] / c["cvr"]
    price_factor_cat = PRODUCT["aov"] / c["cat_aov"]
    cat_anchor = cat_cpa * price_factor_cat * COLD_START_COEF
    comp = COMP_AGG[ch]
    comp_anchor = comp["cpa"] * (PRODUCT["aov"] / comp["aov"])
    benchmark_anchor = ANCHOR_WEIGHT_CATEGORY * cat_anchor + ANCHOR_WEIGHT_COMPETITOR * comp_anchor
    stable_base = round_half_up(min(benchmark_anchor, STABLE_CPA_CAP), 2)
    ANCHORS[ch] = dict(
        cat_cpa=cat_cpa,
        price_factor_cat=price_factor_cat,
        cat_anchor=cat_anchor,
        comp_spend=comp["spend"], comp_orders=comp["orders"], comp_cpa=comp["cpa"], comp_aov=comp["aov"],
        comp_anchor=comp_anchor,
        benchmark_anchor=benchmark_anchor,
        stable_cap=STABLE_CPA_CAP,
        stable_base=stable_base,
        binding="利润率倒推上限约束" if benchmark_anchor > STABLE_CPA_CAP else "类目/竞品锚定",
    )

# 阶段预算：固定权重；渠道预算：综合得分占比+最大余数法取整
for s in STAGES:
    s["budget"] = TOTAL_BUDGET * s["share"]
    s["cpa_cap"] = round_half_up(STABLE_CPA_CAP * s["tolerance"], 2)


def channel_score(stage_name: str, ch: str) -> float:
    w = ALLOC_WEIGHTS[stage_name]
    c = CHANNELS[ch]
    return (c["cold_fit"] * w["cold"] + c["content_fit"] * w["content"]
            + c["conv_eff"] * w["conv"] + c["comp_valid"] * w["valid"])


def allocate_integer(total: float, raw_shares: dict[str, float]) -> tuple[dict[str, int], dict[str, float]]:
    raw = {ch: total * share for ch, share in raw_shares.items()}
    floors = {ch: int(math.floor(v)) for ch, v in raw.items()}
    resid = int(round(total)) - sum(floors.values())
    order = sorted(raw, key=lambda ch: (-(raw[ch] - floors[ch]), CHANNEL_ORDER.index(ch)))
    for ch in order:
        if resid <= 0:
            break
        floors[ch] += 1
        resid -= 1
    assert resid == 0 and sum(floors.values()) == int(round(total))
    return floors, raw


ALLOCATION = {}
for s in STAGES:
    scores = {ch: channel_score(s["name"], ch) for ch in CHANNEL_ORDER}
    denom = sum(scores.values())
    shares = {ch: scores[ch] / denom for ch in CHANNEL_ORDER}
    budgets, raw_budgets = allocate_integer(s["budget"], shares)
    ALLOCATION[s["name"]] = dict(scores=scores, score_sum=denom, shares=shares,
                                 raw_budgets=raw_budgets, budgets=budgets)
    for ch in CHANNEL_ORDER:
        share_final = budgets[ch] / s["budget"]
        assert MIN_CHANNEL_SHARE_IN_STAGE <= share_final <= MAX_CHANNEL_SHARE_IN_STAGE

# 渠道×阶段 9 个投放单元：预算→CPA→订单→GMV/ROAS→点击/曝光
UNITS = []
for s in STAGES:
    for ch in CHANNEL_ORDER:
        base = ANCHORS[ch]["stable_base"]
        target_cpa = round_half_up(base * s["tolerance"], 2)
        budget = float(ALLOCATION[s["name"]]["budgets"][ch])
        orders = int_half_up(budget / target_cpa)
        gmv = orders * PRODUCT["aov"]
        clicks = ceil_int(orders / CHANNELS[ch]["cvr"])
        impressions = ceil_int(clicks / CHANNELS[ch]["ctr"])
        if s["name"] == "测品期":
            target_type = "冷启动学习验证"
            strategy = "小步快跑测试素材/人群/搜索词；达到学习量后再放量"
        elif s["name"] == "放量期":
            target_type = "拉新获客扩张"
            strategy = "放大测品期优胜素材与人群包，按CPA容忍线分层加价"
        else:
            target_type = "销量转化与效率收口"
            strategy = "收口高意向流量，沉淀会员与复购召回人群"
        UNITS.append(dict(
            unit=f"{s['key']}-{CHANNEL_ORDER.index(ch) + 1}", stage=s["name"], dates=s["dates"], ch=ch,
            target_type=target_type, budget=budget, base_cpa=base, tolerance=s["tolerance"],
            target_cpa=target_cpa, orders=orders, gmv=gmv, roas=gmv / budget,
            clicks=clicks, impressions=impressions, ctr=CHANNELS[ch]["ctr"], cvr=CHANNELS[ch]["cvr"],
            strategy=strategy,
        ))

STAGE_TOTALS = {}
for s in STAGES:
    mem = [u for u in UNITS if u["stage"] == s["name"]]
    t = dict(
        budget=sum(u["budget"] for u in mem), orders=sum(u["orders"] for u in mem),
        gmv=sum(u["gmv"] for u in mem), clicks=sum(u["clicks"] for u in mem),
        impressions=sum(u["impressions"] for u in mem),
    )
    t["cpa"] = t["budget"] / t["orders"]
    t["roas"] = t["gmv"] / t["budget"]
    t["net_contrib_per_order"] = LTV_CONTRIB_90D - t["cpa"]
    t["retention"] = 1.0 - t["cpa"] / LTV_CONTRIB_90D
    STAGE_TOTALS[s["name"]] = t

CHANNEL_TOTALS = {}
for ch in CHANNEL_ORDER:
    mem = [u for u in UNITS if u["ch"] == ch]
    t = dict(
        budget=sum(u["budget"] for u in mem), orders=sum(u["orders"] for u in mem),
        gmv=sum(u["gmv"] for u in mem), clicks=sum(u["clicks"] for u in mem),
        impressions=sum(u["impressions"] for u in mem),
    )
    t["share"] = t["budget"] / TOTAL_BUDGET
    t["cpa"] = t["budget"] / t["orders"]
    t["roas"] = t["gmv"] / t["budget"]
    CHANNEL_TOTALS[ch] = t

TOTALS = dict(
    budget=sum(u["budget"] for u in UNITS), orders=sum(u["orders"] for u in UNITS),
    gmv=sum(u["gmv"] for u in UNITS), clicks=sum(u["clicks"] for u in UNITS),
    impressions=sum(u["impressions"] for u in UNITS),
)
TOTALS["cpa"] = TOTALS["budget"] / TOTALS["orders"]
TOTALS["roas"] = TOTALS["gmv"] / TOTALS["budget"]
TOTALS["first_order_contrib"] = TOTALS["orders"] * FIRST_ORDER_CONTRIB
TOTALS["ltv_contrib"] = TOTALS["orders"] * LTV_CONTRIB_90D
TOTALS["ltv_net_after_ads"] = TOTALS["ltv_contrib"] - TOTALS["budget"]
TOTALS["ltv_retention"] = TOTALS["ltv_net_after_ads"] / TOTALS["ltv_contrib"]
TOTALS["inventory_cover"] = PRODUCT["launch_inventory"] / TOTALS["orders"]

assert abs(TOTALS["budget"] - TOTAL_BUDGET) < 0.001
assert STAGE_TOTALS["稳定期"]["retention"] >= STAGES[2]["retention_floor"]
assert all(u["target_cpa"] <= next(s for s in STAGES if s["name"] == u["stage"])["cpa_cap"] + 1e-9 for u in UNITS)

# ============================================================
# 二、样式与OOXML公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE: dict[tuple[str, str], object] = {}
CNY = '#,##0'
CNY2 = '#,##0.00'
NUM0 = '#,##0'
NUM1 = '#,##0.0'
NUM2 = '#,##0.00'
PCT1 = '0.0%'
PCT2 = '0.00%'


def put(ws, row: int, col: int, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row: int, headers: list[str], rows: list[list], fmts=None, widths=None,
          title=None, notes=None, bold_last=False) -> int:
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path: str) -> None:
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


def count_formula_cache(path: str) -> tuple[int, int]:
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    formulas = 0
    cached = 0
    with zipfile.ZipFile(path, "r") as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                root = ET.fromstring(z.read(name))
                for c_el in root.iter(f"{{{ns}}}c"):
                    if c_el.find(f"{{{ns}}}f") is not None:
                        formulas += 1
                        v_el = c_el.find(f"{{{ns}}}v")
                        if v_el is not None and v_el.text not in (None, ""):
                            cached += 1
    return formulas, cached


print("=== 新品冷启动目标定义模型 ===")
print("stable CPA cap", STABLE_CPA_CAP, "LTV contrib", round(LTV_CONTRIB_90D, 4))
for ch in CHANNEL_ORDER:
    a = ANCHORS[ch]
    print(ch, "anchor", round(a["benchmark_anchor"], 4), "base", a["stable_base"], a["binding"])
for st in STAGE_ORDER:
    print(st, STAGE_TOTALS[st])
print("TOTALS", TOTALS)

# ============================================================
# 三、附件01 新品首发任务书与预算
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "首发任务书"
table(ws, 1,
      ["项目", "内容"],
      [
       ["任务名称", "AS-01云感柔纸尿裤新品首发单品推广·广告投放目标定义"],
       ["发布主体", f"{COMPANY}（品牌简称：{ENTITY}）"],
       ["计划日期", PLAN_DATE],
       ["投放窗口", f"{WINDOW}，共{WINDOW_DAYS}天"],
       ["广告总预算", f"{TOTAL_BUDGET:,.0f} CNY（61天合计，审批后不得追加）"],
       ["投放单品", f"{PRODUCT['sku']} {PRODUCT['name']}：{PRODUCT['positioning']}；AOV={PRODUCT['aov']:.0f} CNY/单"],
       ["投放渠道", "抖音电商（巨量千川）/ 天猫（直通车+引力魔方）/ 京东（京东快车+购物触点）"],
       ["数据边界", "本品为新品首发，无本品历史投放花费、GMV、ROAS、CPA或转化率数据；目标必须用品类基准、竞品首发对标与利润率倒推三口径锚定"],
       ["核心交付", "《AS-01云感柔纸尿裤新品首发广告投放目标定义表》：三阶段目标、CPA容忍爬坡、渠道×阶段预算、KPI漏斗与合规映射"],
       ["审批要求", "广告投放经理+品牌营销中心投放负责人+财务BP联签后下发；测品期末只允许按门禁调拨，不改变总预算"],
      ],
      widths=[18, 125],
      title=f"{ENTITY} · 附件01 AS-01新品首发投放任务书（{PLAN_DATE}发布）",
      notes=["口径：全部金额为CNY；订单口径为支付成功且未取消订单；AOV按新品首发到手价109元/单测算。"])
ws2 = wb.create_sheet("阶段与约束")
stage_rows = []
for s in STAGES:
    stage_rows.append([s["name"], s["dates"], s["days"], s["share"], round(s["budget"]), s["tolerance"], s["goal"], s["focus"]])
table(ws2, 1,
      ["阶段", "日期", "天数", "预算权重", "阶段预算CNY", "CPA容忍系数", "阶段目标类型", "运营重点"],
      stage_rows,
      fmts={4: PCT1, 5: CNY, 6: '0.00'},
      widths=[10, 24, 8, 10, 14, 12, 20, 66],
      title=f"{ENTITY} · 附件01 冷启动三阶段定义",
      notes=["阶段权重为测品期25%/放量期45%/稳定期30%；CPA容忍系数为1.25→1.12→1.00，呈逐阶段收紧。"])
ws3 = wb.create_sheet("预算与门禁约束")
table(ws3, 1,
      ["约束编号", "约束项", "阈值/条件", "说明"],
      [
       ["C-01", "总预算", f"{TOTAL_BUDGET:,.0f} CNY", "61天合计；阶段间可根据门禁日内调拨，但总额不变"],
       ["C-02", "阶段预算权重", "测品25%/放量45%/稳定30%", "测品期保障学习量，放量期承担主要增量，稳定期效率收口"],
       ["C-03", "阶段内渠道占比", "20%~45%", "避免冷启动期单一渠道过度集中；按附件05 NC-03评分分配"],
       ["C-04", "CPA容忍爬坡", "测品1.25×/放量1.12×/稳定1.00×稳定锚定CPA", "早期允许学习溢价，稳定期必须回到利润率倒推上限内"],
       ["C-05", "贡献留存门禁", "测品≥10%/放量≥20%/稳定≥30%", "贡献留存率=(90天LTV贡献-实际CPA)/90天LTV贡献"],
       ["C-06", "库存约束", "首发可售库存6,000件，目标订单库存覆盖≥1.30", "按1单1件口径；低于1.30须降量或补货"],
       ["C-07", "测品期学习量", "每渠道目标订单≥150单且素材AB组≥3组", "低于学习量不得直接判断渠道失败"],
       ["C-08", "审批", "投放经理+品牌负责人+财务BP三方联签", "目标定义表审批后作为投放执行唯一依据"],
      ],
      widths=[10, 20, 38, 78],
      title=f"{ENTITY} · 附件01 预算与门禁约束",
      notes=["说明：所有门禁均为目标定义口径；实际执行预警规则另按投放监控SOP处理。"])
wb.save(os.path.join(ATT, "附件01_新品首发任务书与预算.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 类目基准与平台漏斗
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目渠道基准"
cat_rows = []
for ch in CHANNEL_ORDER:
    c = CHANNELS[ch]
    cat_rows.append([ch, c["ad_product"], c["cat_aov"], c["cpc"], c["cvr"], c["ctr"], c["cpc"] / c["cvr"], c["role"]])
table(ws, 1,
      ["渠道", "广告产品", "类目AOV CNY/单", "类目CPC CNY", "类目CVR", "类目CTR", "类目CPA CNY(=CPC/CVR)", "渠道角色"],
      cat_rows,
      fmts={3: CNY2, 4: CNY2, 5: PCT2, 6: PCT2, 7: CNY2},
      widths=[12, 26, 16, 14, 11, 11, 22, 42],
      title=f"{ENTITY} · 附件02 纸尿裤类目渠道基准（2025-12~2026-01平台类目中位数）",
      notes=["口径：类目基准为纸尿裤/婴儿尿裤近60天平台公开与代理后台中位数；类目CPA由CPC/CVR推导，不使用AS-01本品数据。"])
ws2 = wb.create_sheet("渠道能力评分")
score_rows = []
for ch in CHANNEL_ORDER:
    c = CHANNELS[ch]
    score_rows.append([ch, c["cold_fit"], c["content_fit"], c["conv_eff"], c["comp_valid"], c["audience"], c["compliance"]])
table(ws2, 1,
      ["渠道", "冷启动适配指数", "内容种草指数", "转化效率指数", "竞品验证指数", "冷启动建议人群", "合规注意"],
      score_rows,
      fmts={2: '0.00', 3: '0.00', 4: '0.00', 5: '0.00'},
      widths=[12, 15, 14, 14, 14, 56, 56],
      title=f"{ENTITY} · 附件02 渠道冷启动能力评分（0~1）",
      notes=["指数含义：越接近1代表该维度越适合。指数用于附件05 NC-03预算分配，不直接代表CPA高低。"])
ws3 = wb.create_sheet("口径说明")
table(ws3, 1,
      ["字段", "口径"],
      [
       ["类目CTR", "类目广告点击/曝光，近60天中位数"],
       ["类目CVR", "类目广告支付订单/点击，近60天中位数"],
       ["类目CPC", "类目广告单次点击成本，CNY"],
       ["类目CPA", "CPC/CVR推导，用于新品目标锚定；不是AS-01历史值"],
       ["类目AOV", "类目成交单均价99 CNY/单，用于价格带调整"],
       ["冷启动适配指数", "渠道对新品无评价/无历史人群状态下的学习与探索能力"],
       ["竞品验证指数", "竞品在该渠道首发数据的可参考程度与样本充分性"],
      ],
      widths=[20, 110],
      title=f"{ENTITY} · 附件02 类目基准口径说明")
wb.save(os.path.join(ATT, "附件02_类目基准与平台漏斗.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 竞品首发对标
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "竞品投放矩阵"
comp_rows = []
for r in COMPETITOR_ROWS:
    comp_rows.append([r["comp"], r["ch"], r["launch"], r["spend"], r["orders"], r["aov"], r["spend"] / r["orders"], r["note"]])
table(ws, 1,
      ["竞品案例", "渠道", "首发月份", "首发30天花费CNY", "首发30天订单", "竞品AOV CNY/单", "竞品CPA CNY", "样本说明"],
      comp_rows,
      fmts={4: CNY, 5: NUM0, 6: CNY2, 7: CNY2},
      widths=[24, 12, 10, 17, 15, 16, 13, 58],
      title=f"{ENTITY} · 附件03 纸尿裤竞品首发投放矩阵（近180天可观测样本）",
      notes=["口径：竞品名称做匿名化处理；CPA=首发30天花费/首发30天订单；订单含支付成功且未取消订单。"])
ws2 = wb.create_sheet("渠道聚合锚")
agg_rows = []
for ch in CHANNEL_ORDER:
    a = COMP_AGG[ch]
    agg_rows.append([ch, a["spend"], a["orders"], a["cpa"], a["aov"], PRODUCT["aov"] / a["aov"],
                     f"{len([r for r in COMPETITOR_ROWS if r['ch'] == ch])}个竞品样本"])
table(ws2, 1,
      ["渠道", "竞品花费合计CNY", "竞品订单合计", "竞品加权CPA CNY", "订单加权竞品AOV", "AS-01价格调整系数", "样本量"],
      agg_rows,
      fmts={2: CNY, 3: NUM0, 4: CNY2, 5: CNY2, 6: '0.0000'},
      widths=[12, 18, 15, 18, 18, 18, 14],
      title=f"{ENTITY} · 附件03 竞品分渠道聚合锚（用于NC-05）",
      notes=["口径：竞品加权CPA=Σ花费/Σ订单；竞品AOV=Σ(订单×竞品AOV)/Σ订单；价格调整系数=AS-01 AOV/竞品加权AOV。"])
ws3 = wb.create_sheet("案例摘要")
table(ws3, 1,
      ["竞品案例", "定位", "首发观察", "对AS-01启示"],
      [
       ["竞品A·高端超薄纸尿裤", "高端超薄/透气，AOV105", "抖音内容种草带动首发认知；天猫搜索承接稳定；京东样本较小但转化强", "AS-01价格带接近，可作为高端锚主样本"],
       ["竞品B·中端柔护纸尿裤", "中端性价比，AOV96", "低价利益点带来较低CPA，但复购质量与高端心智弱", "不可直接照搬低价打法，只做效率下限参照"],
       ["竞品C·高端夜用纸尿裤", "高端夜用场景，AOV118", "内容教育成本高，天猫高端人群转化偏弱，京东高端人群匹配较好", "AS-01须用透气/柔软检测证据降低教育成本"],
      ],
      widths=[24, 28, 72, 72],
      title=f"{ENTITY} · 附件03 竞品首发案例摘要",
      notes=["说明：竞品数据只用于锚定目标，不构成对竞品经营结果的完整复盘。"])
wb.save(os.path.join(ATT, "附件03_竞品首发对标.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 单品经济性与利润率倒推
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "单品参数"
table(ws, 1,
      ["参数", "数值", "口径/来源", "备注"],
      [
       ["SKU编码", PRODUCT["sku"], "商品中心新品台账", "首发单品"],
       ["商品名称", PRODUCT["name"], "商品中心新品台账", PRODUCT["positioning"]],
       ["AOV", PRODUCT["aov"], "首发到手价109 CNY/单", "按1单1件正装包测算"],
       ["毛利率", PRODUCT["gross_margin"], "财务BP新品成本测算", "扣除产品成本后、未扣平台佣金/履约售后/广告"],
       ["平台佣金率", PRODUCT["platform_commission"], "三渠道综合佣金与服务费估算", "按GMV比例"],
       ["履约售后率", PRODUCT["fulfillment_aftersales"], "仓配/客服/退换货分摊", "按GMV比例"],
       ["首单贡献率", FIRST_ORDER_CONTRIB_RATE, "58%-5%-8%", "广告前首单贡献率"],
       ["首单贡献额", FIRST_ORDER_CONTRIB, "AOV×首单贡献率", "也是首单盈亏平衡CPA"],
       ["90日复购率", PRODUCT["repeat_rate_90d"], "纸尿裤类目会员复购面板+棉朵存量纸尿裤相邻品类参照", "不是AS-01本品历史数据"],
       ["复购客户平均追加订单", PRODUCT["repeat_orders_per_repurchaser"], "90天内复购客户平均追加支付订单", "纸尿裤高耗品属性"],
       ["90天LTV贡献", LTV_CONTRIB_90D, "首单贡献×(1+90日复购率×追加订单数)", "用于利润率倒推CPA上限"],
       ["广告后贡献保留率要求", PRODUCT["retention_required"], "财务BP要求稳定期至少保留30%的90天贡献", "用于抵抗复购不确定性"],
       ["稳定期CPA上限", STABLE_CPA_CAP, "90天LTV贡献×(1-30%)，保留2位", "CNY/单"],
       ["首发可售库存", PRODUCT["launch_inventory"], "供应链首发备货", "按1单1件折算"],
      ],
      fmts={2: NUM2},
      widths=[24, 18, 54, 54],
      title=f"{ENTITY} · 附件04 AS-01单品经济性与利润率倒推参数",
      notes=["口径：贡献均为广告前贡献；首单贡献不是最终投放目标，因为纸尿裤存在高复购，但必须披露首单盈亏平衡点。"])
# 修正文本行数字格式干扰不影响值，仅视觉
for row in ws.iter_rows(min_row=4):
    if isinstance(row[1].value, str):
        row[1].number_format = '@'
ws2 = wb.create_sheet("利润率倒推")
margin_rows = [
    ["步骤1", "首单贡献率", FIRST_ORDER_CONTRIB_RATE, "58%-5%-8%=45%", "广告前首单贡献率"],
    ["步骤2", "首单贡献额", FIRST_ORDER_CONTRIB, "109×45%=49.05 CNY/单", "首单盈亏平衡CPA=49.05；对应首单保本ROAS=2.22"],
    ["步骤3", "90日复购增量贡献", REPEAT_INCREMENT_CONTRIB, "49.05×52%×1.55=39.5343 CNY/首单客户", "纸尿裤高复购使CPA可高于首单保本线"],
    ["步骤4", "90天LTV贡献", LTV_CONTRIB_90D, "49.05×(1+52%×1.55)=88.5843 CNY/首单客户", "利润率倒推分母"],
    ["步骤5", "稳定期CPA上限", STABLE_CPA_CAP, "88.5843×(1-30%)=62.01 CNY/单", "稳定期目标CPA不得突破"],
    ["步骤6", "测品期CPA容忍上限", STAGES[0]["cpa_cap"], "62.01×1.25=77.51 CNY/单", "学习溢价上限"],
    ["步骤7", "放量期CPA容忍上限", STAGES[1]["cpa_cap"], "62.01×1.12=69.45 CNY/单", "放量溢价上限"],
]
table(ws2, 1,
      ["步骤", "指标", "数值", "公式", "解释"],
      margin_rows,
      fmts={3: NUM2},
      widths=[10, 24, 15, 48, 62],
      title=f"{ENTITY} · 附件04 利润率倒推CPA上限（NC-07）",
      notes=["说明：稳定期保留30%的90天贡献后，CPA上限为62.01元；测品/放量期允许学习溢价，但实际投放仍须满足阶段贡献留存门禁。"])
ws3 = wb.create_sheet("复购假设依据")
table(ws3, 1,
      ["依据项", "内容", "使用方式"],
      [
       ["类目复购面板", "纸尿裤为高频消耗品，90天内存在持续补货需求；类目复购率显著高于耐用品", "支持使用90天LTV贡献而非仅首单贡献"],
       ["棉朵相邻品类参照", "存量纸尿裤/拉拉裤会员复购行为可参照，但不等同于AS-01本品历史", "作为复购率52%与追加订单1.55的区间校验"],
       ["保守性折扣", "财务要求稳定期保留30%的90天贡献，不将全部LTV用于买量", "抵御复购不及预期、退货、价格波动风险"],
       ["禁用数据", "AS-01无历史投放/成交数据，禁止使用不存在的本品历史ROAS、CPA、CVR", "确保目标锚定口径合规"],
      ],
      widths=[20, 88, 58],
      title=f"{ENTITY} · 附件04 复购假设与数据边界",
      notes=["说明：若首发90天后复购率低于40%，下一轮目标必须将CPA上限重新下调。"])
wb.save(os.path.join(ATT, "附件04_单品经济性与利润率倒推.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 冷启动目标定义规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标定义规则"
rules = [
    ["NC-01", "数据边界", "AS-01为新品首发，无本品历史投放/成交数据；禁止使用本品历史GMV、ROAS、CPA或CVR", "目标只能由类目基准、竞品首发对标、利润率倒推三口径锚定"],
    ["NC-02", "阶段预算", "阶段预算=总预算×阶段权重；测品期25%、放量期45%、稳定期30%", "测品期保障学习量，放量期承担主要增量，稳定期效率收口"],
    ["NC-03", "渠道预算分配", "渠道得分=冷启动适配×w1+内容种草×w2+转化效率×w3+竞品验证×w4；按阶段内得分占比分配，最大余数法取整；渠道占比约束20%~45%", "测品权重45/25/20/10；放量30/20/35/15；稳定20/10/50/20"],
    ["NC-04", "类目锚定", "类目CPA=CPC/CVR；类目锚定CPA=类目CPA×(AS-01 AOV/类目AOV)×1.15冷启动系数", "冷启动系数反映新品无评价/无历史人群导致的学习成本"],
    ["NC-05", "竞品锚定", "竞品加权CPA=Σ竞品首发花费/Σ竞品首发订单；竞品AOV=订单加权；竞品锚定CPA=竞品CPA×(AS-01 AOV/竞品AOV)", "只用近180天纸尿裤首发样本，按渠道聚合"],
    ["NC-06", "基准锚定", "基准锚定CPA=50%×类目锚定CPA+50%×竞品锚定CPA", "两类外部证据等权，避免单一来源偏误"],
    ["NC-07", "利润率倒推", "首单贡献=AOV×(毛利率58%-平台佣金5%-履约售后8%)；90天LTV贡献=首单贡献×(1+90日复购率52%×追加订单1.55)；稳定期CPA上限=90天LTV贡献×(1-保留率30%)", "稳定期CPA上限=62.01 CNY/单"],
    ["NC-08", "CPA容忍爬坡", "稳定锚定CPA=min(基准锚定CPA,稳定期CPA上限)，保留2位；阶段目标CPA=稳定锚定CPA×容忍系数，测品1.25/放量1.12/稳定1.00，保留2位", "目标CPA不得超过同阶段利润率容忍上限"],
    ["NC-09", "KPI漏斗反推", "目标订单=ROUND(预算/目标CPA,0)；目标GMV=订单×AOV109；目标ROAS=GMV/预算；目标点击=ROUNDUP(订单/渠道CVR,0)；目标曝光=ROUNDUP(点击/渠道CTR,0)", "订单/点击/曝光为整数目标，曝光为保底需求量"],
    ["NC-10", "阶段门禁", "贡献留存率=(90天LTV贡献-实际CPA)/90天LTV贡献；测品≥10%、放量≥20%、稳定≥30%；测品期末每渠道≥150单且素材AB≥3组才可进入放量", "不满足门禁则暂停放量、重做素材/人群或下调预算"],
]
table(ws, 1,
      ["规则编号", "规则项", "定义/公式", "说明"],
      rules,
      widths=[10, 18, 92, 58],
      title=f"{ENTITY} · 附件05 AS-01新品冷启动广告投放目标定义规则 NC-01~10",
      notes=["说明：本规则是交付物唯一计算口径；不得自设权重或用不存在的新品历史数据替代。"])
ws2 = wb.create_sheet("目标类型与合规")
table(ws2, 1,
      ["阶段", "目标类型", "平台目标映射", "合规要求"],
      [
       ["测品期", "冷启动学习验证", "抖音=商品成交/直播间成交+宽人群探索；天猫=关键词/人群测试；京东=类目高意向测试", "所有素材先审后投；不得使用绝对化用语或医疗功效宣称"],
       ["放量期", "拉新获客扩张", "抖音=新客成交/达人切片放大；天猫=新客人群与搜索词扩量；京东=类目拉新与竞品词拓展", "拉新人群排除近180天购买人群；价格利益点须真实"],
       ["稳定期", "销量转化与效率收口", "抖音=成交优化+复购人群沉淀；天猫=加购召回/搜索收割；京东=高意向转化/品质背书", "不得夸大王牌/第一/最安全等表述；检测证据须留档"],
      ],
      widths=[12, 22, 76, 72],
      title=f"{ENTITY} · 附件05 目标类型与合规映射",
      notes=["合规底线：柔软/透气/吸收量等宣称须有检测或实验依据；禁止治疗红屁屁、100%防漏、最薄第一等绝对化或医疗功效表达。"])
ws3 = wb.create_sheet("阶段门禁")
table(ws3, 1,
      ["阶段节点", "监控指标", "通过线", "未通过动作"],
      [
       ["测品期第7天", "CTR/加购成本/素材完播或点击质量", "CTR不低于类目基准80%；素材AB至少3组进入学习", "替换素材钩子与人群包，不做CPA终局判断"],
       ["测品期末", "订单量/CPA/渠道信号", "每渠道≥150单；素材AB≥3组；CPA≤测品容忍上限", "未达学习量延长3天或降档放量预算"],
       ["放量期第7天", "CPA/转化率/库存消耗", "CPA≤放量容忍上限；库存覆盖预测≥1.30", "降高出价10%-15%，收缩低效人群，补库存"],
       ["稳定期第7天", "CPA/复购人群沉淀/评价数", "CPA≤稳定锚定上限；评价与问大家内容可支撑转化", "若CPA超线，停止扩量并切换搜索/高意向流量"],
       ["首发期末", "90天贡献留存率", "测品≥10%/放量≥20%/稳定≥30%；整体≥20%", "复购率低于40%时重算下一轮CPA上限"],
      ],
      widths=[18, 34, 50, 58],
      title=f"{ENTITY} · 附件05 冷启动阶段门禁",
      notes=["说明：阶段门禁用于目标管理，不是自动关停规则；实际执行仍需结合日内消耗与库存。"])
wb.save(os.path.join(ATT, "附件05_冷启动目标定义规则.xlsx"))
print("att05 done")

# ============================================================
# 八、deliverable《AS-01云感柔纸尿裤新品首发广告投放目标定义表.xlsx》7 sheets
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "目标定义总表"
ws2 = wb.create_sheet("三阶段CPA爬坡")
ws3 = wb.create_sheet("渠道×阶段明细")
ws4 = wb.create_sheet("目标锚定复算")
ws5 = wb.create_sheet("预算分配测算")
ws6 = wb.create_sheet("KPI漏斗反推")
ws7 = wb.create_sheet("目标类型与合规映射")

# ---- Sheet3 渠道×阶段明细（先写，供其他表引用）----
detail_rows = []
UNIT_ROW = {}
for idx, u in enumerate(UNITS):
    rr = 4 + idx
    UNIT_ROW[(u["stage"], u["ch"])] = rr
    detail_rows.append([
        u["unit"], u["ch"], u["stage"], u["dates"], u["target_type"],
        round(u["budget"]), round(u["base_cpa"], 2), u["tolerance"],
        (f"=ROUND(G{rr}*H{rr},2)", round(u["target_cpa"], 2)),
        (f"=ROUND(F{rr}/I{rr},0)", u["orders"]),
        (f"=J{rr}*109", round(u["gmv"])),
        (f"=K{rr}/F{rr}", round(u["roas"], 6)),
        (f"=ROUNDUP(J{rr}/P{rr},0)", u["clicks"]),
        (f"=ROUNDUP(M{rr}/O{rr},0)", u["impressions"]),
        u["ctr"], u["cvr"], u["strategy"],
    ])
detail_rows.append([
    "合计/加权", "—", "—", WINDOW, "—",
    ("=SUM(F4:F12)", round(TOTALS["budget"])), "—", "—",
    ("=F13/J13", round(TOTALS["cpa"], 6)),
    ("=SUM(J4:J12)", TOTALS["orders"]),
    ("=SUM(K4:K12)", round(TOTALS["gmv"])),
    ("=K13/F13", round(TOTALS["roas"], 6)),
    ("=SUM(M4:M12)", TOTALS["clicks"]),
    ("=SUM(N4:N12)", TOTALS["impressions"]),
    "—", "—", "合计行CPA/ROAS为加权口径",
])
table(ws3, 1,
      ["投放单元", "渠道", "阶段", "阶段窗口", "目标类型", "预算CNY", "稳定锚定CPA", "容忍系数", "目标CPA上限",
       "目标订单", "目标GMV CNY", "目标ROAS", "目标点击", "目标曝光", "CTR基准", "CVR基准", "策略要点"],
      detail_rows,
      fmts={6: CNY, 7: CNY2, 8: '0.00', 9: CNY2, 10: NUM0, 11: CNY, 12: '0.000',
            13: NUM0, 14: NUM0, 15: PCT2, 16: PCT2},
      widths=[11, 12, 10, 24, 20, 12, 13, 10, 13, 11, 14, 10, 11, 13, 10, 10, 56],
      title=f"{ENTITY} · AS-01新品首发渠道×阶段投放目标定义表（{WINDOW}，预算{TOTAL_BUDGET:,.0f} CNY）",
      notes=["公式：目标CPA=稳定锚定CPA×阶段容忍系数；订单=ROUND(预算/CPA,0)；GMV=订单×109；点击=ROUNDUP(订单/CVR,0)；曝光=ROUNDUP(点击/CTR,0)。"],
      bold_last=True)

# ---- Sheet1 目标定义总表 ----
summary_rows = [
    ["投放窗口", WINDOW, "2026-03-01~2026-04-30共61天", "测品14天/放量21天/稳定26天"],
    ["总预算CNY", ("='渠道×阶段明细'!F13", round(TOTALS["budget"])), "附件01 C-01", "测品60,000/放量108,000/稳定72,000"],
    ["目标订单", ("='渠道×阶段明细'!J13", TOTALS["orders"]), "NC-09：ROUND(预算/目标CPA,0)", "9个渠道×阶段单元合计"],
    ["目标GMV CNY", ("='渠道×阶段明细'!K13", round(TOTALS["gmv"])), "订单×AOV109", "直接归因GMV目标"],
    ["加权目标CPA CNY", ("='渠道×阶段明细'!I13", round(TOTALS["cpa"], 6)), "总预算/目标订单", "整体学习期CPA高于稳定期属容忍爬坡设计"],
    ["加权目标ROAS", ("='渠道×阶段明细'!L13", round(TOTALS["roas"], 6)), "目标GMV/总预算", "直接ROAS；稳定期为1.830"],
    ["目标点击", ("='渠道×阶段明细'!M13", TOTALS["clicks"]), "ROUNDUP(订单/渠道CVR,0)", "流量保底需求"],
    ["目标曝光", ("='渠道×阶段明细'!N13", TOTALS["impressions"]), "ROUNDUP(点击/渠道CTR,0)", "流量保底需求"],
    ["整体90天贡献留存率", (f"=('渠道×阶段明细'!J13*{LTV_CONTRIB_90D}-'渠道×阶段明细'!F13)/('渠道×阶段明细'!J13*{LTV_CONTRIB_90D})", round(TOTALS["ltv_retention"], 6)), "(90天LTV贡献-CPA)/90天LTV贡献", "整体25.4%；稳定期32.8%，满足阶段门禁"],
    ["库存覆盖倍数", (f"={PRODUCT['launch_inventory']}/'渠道×阶段明细'!J13", round(TOTALS["inventory_cover"], 6)), "首发库存6,000/目标订单", "1.65倍，高于1.30约束"],
    ["目标锚定结论", "抖音电商59.28 / 天猫62.01 / 京东57.52 CNY", "类目基准50%+竞品首发50%，再受利润率倒推上限约束", "天猫基准锚62.41超过上限62.01，故由利润率倒推约束"],
    ["CPA爬坡结论", "测品1.25×→放量1.12×→稳定1.00×", "阶段目标CPA逐阶段收紧", "加权CPA：74.53→66.75→59.55"],
    ["审批结论", "可下发", "预算合计准确、CPA不越上限、库存覆盖达标、合规映射完整", "须按阶段门禁复核放量"],
]
table(ws1, 1,
      ["指标", "数值", "口径/公式", "说明"],
      summary_rows,
      widths=[24, 38, 58, 62],
      title=f"{ENTITY} · AS-01云感柔纸尿裤新品首发广告投放目标定义总表（{PLAN_DATE}）",
      notes=["口径：金额均为CNY；本品无历史投放数据，全部目标由类目基准、竞品首发对标与利润率倒推锚定。"])
# 数字格式修正
for r in range(4, 4 + len(summary_rows)):
    label = ws1.cell(row=r, column=1).value
    if label in ("总预算CNY", "目标GMV CNY"):
        ws1.cell(row=r, column=2).number_format = CNY
    elif label in ("目标订单", "目标点击", "目标曝光"):
        ws1.cell(row=r, column=2).number_format = NUM0
    elif label in ("加权目标CPA CNY",):
        ws1.cell(row=r, column=2).number_format = CNY2
    elif label in ("加权目标ROAS", "库存覆盖倍数"):
        ws1.cell(row=r, column=2).number_format = '0.000'
    elif label == "整体90天贡献留存率":
        ws1.cell(row=r, column=2).number_format = PCT1
wrap_all(ws1, 1)

# ---- Sheet2 三阶段CPA爬坡 ----
ws2.cell(row=1, column=1, value=f"{ENTITY} · AS-01新品冷启动三阶段目标与CPA容忍爬坡").font = TITLE_FONT
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
ws2.cell(row=3, column=1, value="一、利润率倒推链（附件04/附件05 NC-07）").font = SECT_FONT
for c, h in enumerate(["项目", "数值", "说明"], 1):
    put(ws2, 4, c, h, bold=True, fill=HDR_FILL)
econ_rows = [
    ["AOV CNY/单", PRODUCT["aov"], "首发到手价"],
    ["首单贡献率", FIRST_ORDER_CONTRIB_RATE, "毛利率58%-平台佣金5%-履约售后8%"],
    ["首单贡献额 CNY/单", ("=B5*B6", round(FIRST_ORDER_CONTRIB, 4)), "首单盈亏平衡CPA；对应首单保本ROAS=2.222"],
    ["90日复购率", PRODUCT["repeat_rate_90d"], "类目复购面板+相邻品类参照"],
    ["复购客户平均追加订单", PRODUCT["repeat_orders_per_repurchaser"], "90天内复购客户平均追加支付订单"],
    ["90天LTV贡献 CNY/首单客户", ("=B7*(1+B8*B9)", round(LTV_CONTRIB_90D, 4)), "首单贡献×(1+52%×1.55)"],
    ["稳定期CPA上限 CNY/单", ("=ROUND(B10*(1-0.3),2)", STABLE_CPA_CAP), "保留30%的90天贡献后，可承受的最高稳定CPA"],
]
for ri, row in enumerate(econ_rows, 5):
    for ci, v in enumerate(row, 1):
        put(ws2, ri, ci, v)
for rr, fmt in [(5, CNY2), (6, PCT1), (7, CNY2), (8, PCT1), (9, '0.00'), (10, CNY2), (11, CNY2)]:
    ws2.cell(row=rr, column=2).number_format = fmt

ws2.cell(row=13, column=1, value="二、阶段目标与贡献留存门禁").font = SECT_FONT
stage_headers = ["阶段", "预算CNY", "容忍系数", "利润率CPA上限", "目标订单", "加权CPA", "目标GMV CNY", "直接ROAS", "90天贡献留存率", "阶段门禁"]
for c, h in enumerate(stage_headers, 1):
    put(ws2, 14, c, h, bold=True, fill=HDR_FILL)
for i, s in enumerate(STAGES):
    rr = 15 + i
    st = STAGE_TOTALS[s["name"]]
    vals = [
        s["name"],
        (f"=SUMIFS('渠道×阶段明细'!$F$4:$F$12,'渠道×阶段明细'!$C$4:$C$12,$A{rr})", round(st["budget"])),
        s["tolerance"],
        (f"=ROUND($B$11*C{rr},2)", round(s["cpa_cap"], 2)),
        (f"=SUMIFS('渠道×阶段明细'!$J$4:$J$12,'渠道×阶段明细'!$C$4:$C$12,$A{rr})", st["orders"]),
        (f"=B{rr}/E{rr}", round(st["cpa"], 6)),
        (f"=SUMIFS('渠道×阶段明细'!$K$4:$K$12,'渠道×阶段明细'!$C$4:$C$12,$A{rr})", round(st["gmv"])),
        (f"=G{rr}/B{rr}", round(st["roas"], 6)),
        (f"=(E{rr}*$B$10-B{rr})/(E{rr}*$B$10)", round(st["retention"], 6)),
        f"留存率≥{s['retention_floor']:.0%}；{s['focus']}",
    ]
    for ci, v in enumerate(vals, 1):
        put(ws2, rr, ci, v)
# 合计行
rr = 18
total_vals = [
    "合计/整体",
    ("=SUM(B15:B17)", round(TOTALS["budget"])), "—", "—",
    ("=SUM(E15:E17)", TOTALS["orders"]),
    ("=B18/E18", round(TOTALS["cpa"], 6)),
    ("=SUM(G15:G17)", round(TOTALS["gmv"])),
    ("=G18/B18", round(TOTALS["roas"], 6)),
    (f"=(E18*$B$10-B18)/(E18*$B$10)", round(TOTALS["ltv_retention"], 6)),
    "整体留存率≥20%；稳定期必须≥30%",
]
for ci, v in enumerate(total_vals, 1):
    put(ws2, rr, ci, v, bold=True)
for rr in range(15, 19):
    for ci, fmt in [(2, CNY), (3, '0.00'), (4, CNY2), (5, NUM0), (6, CNY2), (7, CNY), (8, '0.000'), (9, PCT1)]:
        ws2.cell(row=rr, column=ci).number_format = fmt

ws2.cell(row=21, column=1, value="三、分渠道CPA锚定与容忍爬坡矩阵").font = SECT_FONT
cpa_headers = ["渠道", "类目锚定CPA", "竞品锚定CPA", "基准锚定CPA", "稳定锚定CPA", "测品目标CPA", "放量目标CPA", "稳定目标CPA", "约束来源"]
for c, h in enumerate(cpa_headers, 1):
    put(ws2, 22, c, h, bold=True, fill=HDR_FILL)
for i, ch in enumerate(CHANNEL_ORDER):
    rr = 23 + i
    ar = 4 + i  # 目标锚定复算表数据行
    a = ANCHORS[ch]
    vals = [
        ch,
        (f"='目标锚定复算'!H{ar}", round(a["cat_anchor"], 4)),
        (f"='目标锚定复算'!M{ar}", round(a["comp_anchor"], 4)),
        (f"='目标锚定复算'!N{ar}", round(a["benchmark_anchor"], 4)),
        (f"='目标锚定复算'!P{ar}", round(a["stable_base"], 2)),
        (f"=ROUND(E{rr}*1.25,2)", round(a["stable_base"] * 1.25, 2)),
        (f"=ROUND(E{rr}*1.12,2)", round(a["stable_base"] * 1.12, 2)),
        (f"=ROUND(E{rr},2)", round(a["stable_base"], 2)),
        (f"='目标锚定复算'!Q{ar}", a["binding"]),
    ]
    for ci, v in enumerate(vals, 1):
        put(ws2, rr, ci, v)
    for ci in range(2, 9):
        ws2.cell(row=rr, column=ci).number_format = CNY2
ws2.cell(row=27, column=1, value="口径：天猫基准锚定CPA 62.41高于利润率倒推上限62.01，因此稳定锚定CPA受利润率约束；抖音/京东由类目+竞品锚定。测品/放量/稳定目标CPA按1.25/1.12/1.00容忍系数爬坡。").font = NOTE_FONT
ws2.merge_cells(start_row=27, start_column=1, end_row=27, end_column=10)
autowidth(ws2, [20, 15, 15, 15, 15, 15, 15, 15, 15, 70])
wrap_all(ws2, 1)

# ---- Sheet4 目标锚定复算 ----
anchor_rows = []
for i, ch in enumerate(CHANNEL_ORDER):
    rr = 4 + i
    a = ANCHORS[ch]
    c = CHANNELS[ch]
    anchor_rows.append([
        ch,
        c["cpc"], c["cvr"],
        (f"=B{rr}/C{rr}", round(a["cat_cpa"], 6)),
        c["cat_aov"],
        (f"=109/E{rr}", round(a["price_factor_cat"], 6)),
        COLD_START_COEF,
        (f"=D{rr}*F{rr}*G{rr}", round(a["cat_anchor"], 6)),
        a["comp_spend"], a["comp_orders"],
        (f"=I{rr}/J{rr}", round(a["comp_cpa"], 6)),
        round(a["comp_aov"], 6),
        (f"=K{rr}*109/L{rr}", round(a["comp_anchor"], 6)),
        (f"=(H{rr}+M{rr})/2", round(a["benchmark_anchor"], 6)),
        STABLE_CPA_CAP,
        (f"=ROUND(MIN(N{rr},O{rr}),2)", round(a["stable_base"], 2)),
        (f"=IF(N{rr}>O{rr},\"利润率倒推上限约束\",\"类目/竞品锚定\")", a["binding"]),
    ])
table(ws4, 1,
      ["渠道", "类目CPC", "类目CVR", "类目CPA", "类目AOV", "价格调整系数", "冷启动系数", "类目锚定CPA",
       "竞品花费CNY", "竞品订单", "竞品加权CPA", "竞品加权AOV", "竞品锚定CPA", "基准锚定CPA", "稳定期利润率上限", "稳定锚定CPA", "约束来源"],
      anchor_rows,
      fmts={2: CNY2, 3: PCT2, 4: CNY2, 5: CNY2, 6: '0.0000', 7: '0.00', 8: CNY2, 9: CNY, 10: NUM0,
            11: CNY2, 12: CNY2, 13: CNY2, 14: CNY2, 15: CNY2, 16: CNY2},
      widths=[12, 11, 10, 11, 11, 13, 11, 13, 14, 11, 14, 14, 13, 13, 16, 13, 24],
      title=f"{ENTITY} · AS-01新品无历史数据条件下的目标CPA锚定复算",
      notes=["公式：类目锚定=(CPC/CVR)×(AS-01 AOV/类目AOV)×1.15；竞品锚定=(Σ竞品花费/Σ竞品订单)×(AS-01 AOV/竞品订单加权AOV)；基准锚定=类目50%+竞品50%；稳定锚定=min(基准锚定,利润率上限62.01)。"])
wrap_all(ws4, 1)

# ---- Sheet5 预算分配测算 ----
alloc_rows = []
idx = 0
for s in STAGES:
    alloc = ALLOCATION[s["name"]]
    for ch in CHANNEL_ORDER:
        rr = 4 + idx
        c = CHANNELS[ch]
        w = ALLOC_WEIGHTS[s["name"]]
        score = alloc["scores"][ch]
        share = alloc["shares"][ch]
        raw_budget = alloc["raw_budgets"][ch]
        final_budget = alloc["budgets"][ch]
        vals = [
            s["name"], ch, c["cold_fit"], c["content_fit"], c["conv_eff"], c["comp_valid"],
            w["cold"], w["content"], w["conv"], w["valid"],
            (f"=C{rr}*G{rr}+D{rr}*H{rr}+E{rr}*I{rr}+F{rr}*J{rr}", round(score, 8)),
            (f"=SUMIFS(K$4:K$12,A$4:A$12,A{rr})", round(alloc["score_sum"], 8)),
            (f"=K{rr}/L{rr}", round(share, 8)),
            round(s["budget"]),
            (f"=M{rr}*N{rr}", round(raw_budget, 4)),
            final_budget,
            (f"=P{rr}/N{rr}", round(final_budget / s["budget"], 8)),
            (f"=IF(AND(Q{rr}>={MIN_CHANNEL_SHARE_IN_STAGE},Q{rr}<={MAX_CHANNEL_SHARE_IN_STAGE}),\"通过\",\"复核\")", "通过"),
        ]
        alloc_rows.append(vals)
        idx += 1
alloc_rows.append(["合计", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—",
                   ("=SUM(P4:P12)", round(TOTALS["budget"])),
                   ("=P13/240000", 1.0), "通过"])
table(ws5, 1,
      ["阶段", "渠道", "冷启动适配", "内容种草", "转化效率", "竞品验证", "冷启动权重", "内容权重", "转化权重", "验证权重",
       "综合得分", "阶段得分合计", "得分占比", "阶段预算CNY", "原始预算CNY", "取整预算CNY", "取整占比", "约束校验"],
      alloc_rows,
      fmts={3: '0.00', 4: '0.00', 5: '0.00', 6: '0.00', 7: PCT1, 8: PCT1, 9: PCT1, 10: PCT1,
            11: '0.0000', 12: '0.0000', 13: PCT2, 14: CNY, 15: CNY2, 16: CNY, 17: PCT2},
      widths=[10, 12, 12, 11, 11, 11, 11, 10, 10, 10, 11, 13, 11, 14, 14, 13, 10, 10],
      title=f"{ENTITY} · AS-01冷启动三阶段渠道预算分配测算（NC-03）",
      notes=["取整规则：原始预算按得分占比计算，向下取整后按小数部分最大余数补足，保证每阶段合计精确等于阶段预算；所有渠道取整占比均在20%~45%约束内。"],
      bold_last=True)
wrap_all(ws5, 1)

# ---- Sheet6 KPI漏斗反推 ----
funnel_rows = []
for idx, u in enumerate(UNITS):
    rr = 4 + idx
    funnel_rows.append([
        u["unit"], u["stage"], u["ch"],
        (f"='渠道×阶段明细'!F{rr}", round(u["budget"])),
        (f"='渠道×阶段明细'!I{rr}", round(u["target_cpa"], 2)),
        (f"='渠道×阶段明细'!J{rr}", u["orders"]),
        (f"='渠道×阶段明细'!K{rr}", round(u["gmv"])),
        (f"='渠道×阶段明细'!L{rr}", round(u["roas"], 6)),
        u["cvr"],
        (f"='渠道×阶段明细'!M{rr}", u["clicks"]),
        u["ctr"],
        (f"='渠道×阶段明细'!N{rr}", u["impressions"]),
        (f"=IF(AND(F{rr}=ROUND(D{rr}/E{rr},0),J{rr}=ROUNDUP(F{rr}/I{rr},0),L{rr}=ROUNDUP(J{rr}/K{rr},0)),\"通过\",\"复核\")", "通过"),
    ])
funnel_rows.append([
    "合计/加权", "—", "—",
    ("=SUM(D4:D12)", round(TOTALS["budget"])),
    ("=D13/F13", round(TOTALS["cpa"], 6)),
    ("=SUM(F4:F12)", TOTALS["orders"]),
    ("=SUM(G4:G12)", round(TOTALS["gmv"])),
    ("=G13/D13", round(TOTALS["roas"], 6)),
    "—",
    ("=SUM(J4:J12)", TOTALS["clicks"]),
    "—",
    ("=SUM(L4:L12)", TOTALS["impressions"]),
    "通过",
])
table(ws6, 1,
      ["投放单元", "阶段", "渠道", "预算CNY", "目标CPA", "目标订单", "目标GMV CNY", "目标ROAS", "CVR", "目标点击", "CTR", "目标曝光", "漏斗校验"],
      funnel_rows,
      fmts={4: CNY, 5: CNY2, 6: NUM0, 7: CNY, 8: '0.000', 9: PCT2, 10: NUM0, 11: PCT2, 12: NUM0},
      widths=[11, 10, 12, 12, 11, 10, 14, 10, 10, 11, 10, 13, 10],
      title=f"{ENTITY} · AS-01 KPI漏斗反推复核表（NC-09）",
      notes=["反推链：预算→目标CPA→目标订单→目标GMV/ROAS；订单→点击（按CVR）→曝光（按CTR）。点击与曝光为向上取整的流量保底需求。"],
      bold_last=True)
wrap_all(ws6, 1)

# ---- Sheet7 目标类型与合规映射 ----
map_rows = []
for u in UNITS:
    ch = CHANNELS[u["ch"]]
    if u["stage"] == "测品期":
        platform_obj = {
            "抖音电商": "商品成交/直播间成交+宽人群探索",
            "天猫": "关键词/人群小包测试",
            "京东": "类目高意向与价格带测试",
        }[u["ch"]]
        evidence = "素材脚本、检测报告、落地页截图先审后投"
    elif u["stage"] == "放量期":
        platform_obj = {
            "抖音电商": "新客成交+达人切片放大",
            "天猫": "新客人群/搜索词扩量",
            "京东": "类目拉新/竞品词拓展",
        }[u["ch"]]
        evidence = "新客人群排除近180天购买人群；利益点价格可核销"
    else:
        platform_obj = {
            "抖音电商": "成交优化+复购人群沉淀",
            "天猫": "加购召回/搜索收割",
            "京东": "高意向转化/品质背书",
        }[u["ch"]]
        evidence = "评价、问大家、检测报告编号与会员人群沉淀留档"
    map_rows.append([u["unit"], u["stage"], u["ch"], u["target_type"], platform_obj, ch["audience"], evidence, ch["compliance"]])
table(ws7, 1,
      ["投放单元", "阶段", "渠道", "目标类型", "平台目标映射", "人群口径", "投放证据/留档", "合规要求"],
      map_rows,
      widths=[11, 10, 12, 22, 34, 46, 52, 56],
      title=f"{ENTITY} · AS-01目标类型与合规映射表",
      notes=["合规底线：禁止绝对化用语、禁止医疗/治疗功效宣称、禁止虚构检测结论；柔软/透气/吸收量等表述须有检测或实验依据。"])
start = 15
ws7.cell(row=start, column=1, value="阶段门禁与放量决策").font = SECT_FONT
for c, h in enumerate(["阶段节点", "通过线", "未通过动作", "责任角色"], 1):
    put(ws7, start + 1, c, h, bold=True, fill=HDR_FILL)
gate_rows = [
    ["测品期第7天", "CTR不低于类目基准80%；素材AB至少3组进入学习", "替换素材钩子与人群包，不做渠道终局判断", "投放运营专员"],
    ["测品期末", "每渠道≥150单且CPA≤测品容忍上限", "延长3天学习或降低放量期该渠道预算", "广告投放经理"],
    ["放量期第7天", "CPA≤放量容忍上限且库存覆盖预测≥1.30", "降高出价10%-15%；收缩低效人群；同步补库存", "广告投放经理+供应链计划"],
    ["稳定期第7天", "CPA≤稳定锚定上限；评价与问大家内容可支撑转化", "停止扩量，预算切向搜索/高意向流量", "品牌营销中心投放负责人"],
    ["首发期末", "稳定期贡献留存率≥30%，整体≥20%", "若90日复购率低于40%，下一轮重算CPA上限", "财务BP+增长经理"],
]
for ridx, row in enumerate(gate_rows, start + 2):
    for cno, v in enumerate(row, 1):
        put(ws7, ridx, cno, v)
autowidth(ws7, [11, 10, 12, 22, 34, 46, 52, 56])
wrap_all(ws7, 1)

# 保存交付物并写入OOXML公式缓存
deliverable_name = "AS-01云感柔纸尿裤新品首发广告投放目标定义表.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
save_with_cache(wb, deliverable_path)
formulas, cached = count_formula_cache(deliverable_path)
print("deliverable done; formula cells", formulas, "cached", cached)
assert formulas > 0 and formulas == cached

# ============================================================
# 九、stats.json：全部关键数字自洽证据
# ============================================================
def rv(x, nd=6):
    return round(x, nd) if isinstance(x, float) else x


stats = dict(
    tid=TID,
    scenario="纸尿裤新品首发单品推广冷启动：测品期→放量期→稳定期三阶段目标定义+CPA容忍度爬坡",
    plan_date=PLAN_DATE,
    window=WINDOW,
    window_days=WINDOW_DAYS,
    entity=ENTITY,
    company=COMPANY,
    currency=CURRENCY,
    differentiation="区别于黑五大促/开学季既有单品/年货节全品类/东南亚跨境：本题为国内三渠道新品无历史数据冷启动，核心是三阶段CPA容忍爬坡与类目+竞品+利润率三口径锚定",
    product=dict(
        sku=PRODUCT["sku"], name=PRODUCT["name"], category=PRODUCT["cat"], aov=PRODUCT["aov"],
        gross_margin=PRODUCT["gross_margin"], platform_commission=PRODUCT["platform_commission"],
        fulfillment_aftersales=PRODUCT["fulfillment_aftersales"], launch_inventory=PRODUCT["launch_inventory"],
    ),
    economics=dict(
        first_order_contrib_rate=round(FIRST_ORDER_CONTRIB_RATE, 6),
        first_order_contrib=round(FIRST_ORDER_CONTRIB, 4),
        first_order_breakeven_cpa=round(FIRST_ORDER_BREAKEVEN_CPA, 4),
        first_order_breakeven_roas=round(FIRST_ORDER_BREAKEVEN_ROAS, 6),
        repeat_rate_90d=PRODUCT["repeat_rate_90d"],
        repeat_orders_per_repurchaser=PRODUCT["repeat_orders_per_repurchaser"],
        repeat_increment_contrib=round(REPEAT_INCREMENT_CONTRIB, 4),
        ltv_contrib_90d=round(LTV_CONTRIB_90D, 4),
        retention_required=PRODUCT["retention_required"],
        stable_cpa_cap_exact=round(STABLE_CPA_CAP_EXACT, 6),
        stable_cpa_cap=STABLE_CPA_CAP,
    ),
    rules=dict(
        stage_budget_weights={s["name"]: s["share"] for s in STAGES},
        cpa_tolerance={s["name"]: s["tolerance"] for s in STAGES},
        retention_floor={s["name"]: s["retention_floor"] for s in STAGES},
        cold_start_coef=COLD_START_COEF,
        anchor_weight_category=ANCHOR_WEIGHT_CATEGORY,
        anchor_weight_competitor=ANCHOR_WEIGHT_COMPETITOR,
        min_channel_share_in_stage=MIN_CHANNEL_SHARE_IN_STAGE,
        max_channel_share_in_stage=MAX_CHANNEL_SHARE_IN_STAGE,
        allocation_weights=ALLOC_WEIGHTS,
        kpi_formula="orders=ROUND(budget/target_cpa,0); gmv=orders*AOV; clicks=ROUNDUP(orders/CVR,0); impressions=ROUNDUP(clicks/CTR,0)",
    ),
    stages=[dict(
        name=s["name"], dates=s["dates"], days=s["days"], share=s["share"], budget=round(s["budget"], 2),
        tolerance=s["tolerance"], cpa_cap=round(s["cpa_cap"], 2), goal=s["goal"], focus=s["focus"],
        orders=STAGE_TOTALS[s["name"]]["orders"], gmv=round(STAGE_TOTALS[s["name"]]["gmv"], 2),
        clicks=STAGE_TOTALS[s["name"]]["clicks"], impressions=STAGE_TOTALS[s["name"]]["impressions"],
        weighted_cpa=round(STAGE_TOTALS[s["name"]]["cpa"], 6), roas=round(STAGE_TOTALS[s["name"]]["roas"], 6),
        retention=round(STAGE_TOTALS[s["name"]]["retention"], 6),
        net_contrib_per_order=round(STAGE_TOTALS[s["name"]]["net_contrib_per_order"], 6),
    ) for s in STAGES],
    channels={ch: dict(
        ctr=CHANNELS[ch]["ctr"], cvr=CHANNELS[ch]["cvr"], cpc=CHANNELS[ch]["cpc"], cat_aov=CHANNELS[ch]["cat_aov"],
        cold_fit=CHANNELS[ch]["cold_fit"], content_fit=CHANNELS[ch]["content_fit"],
        conv_eff=CHANNELS[ch]["conv_eff"], comp_valid=CHANNELS[ch]["comp_valid"],
        budget=round(CHANNEL_TOTALS[ch]["budget"], 2), budget_share=round(CHANNEL_TOTALS[ch]["share"], 6),
        orders=CHANNEL_TOTALS[ch]["orders"], gmv=round(CHANNEL_TOTALS[ch]["gmv"], 2),
        clicks=CHANNEL_TOTALS[ch]["clicks"], impressions=CHANNEL_TOTALS[ch]["impressions"],
        weighted_cpa=round(CHANNEL_TOTALS[ch]["cpa"], 6), roas=round(CHANNEL_TOTALS[ch]["roas"], 6),
    ) for ch in CHANNEL_ORDER},
    anchors={ch: dict(
        cat_cpa=round(ANCHORS[ch]["cat_cpa"], 6), price_factor_cat=round(ANCHORS[ch]["price_factor_cat"], 6),
        cat_anchor=round(ANCHORS[ch]["cat_anchor"], 6),
        comp_spend=ANCHORS[ch]["comp_spend"], comp_orders=ANCHORS[ch]["comp_orders"],
        comp_cpa=round(ANCHORS[ch]["comp_cpa"], 6), comp_aov=round(ANCHORS[ch]["comp_aov"], 6),
        comp_anchor=round(ANCHORS[ch]["comp_anchor"], 6),
        benchmark_anchor=round(ANCHORS[ch]["benchmark_anchor"], 6),
        stable_cpa_cap=STABLE_CPA_CAP, stable_base=round(ANCHORS[ch]["stable_base"], 2), binding=ANCHORS[ch]["binding"],
        target_cpa_by_stage={s["name"]: round_half_up(ANCHORS[ch]["stable_base"] * s["tolerance"], 2) for s in STAGES},
    ) for ch in CHANNEL_ORDER},
    allocation={s["name"]: {ch: dict(
        score=round(ALLOCATION[s["name"]]["scores"][ch], 8),
        share=round(ALLOCATION[s["name"]]["shares"][ch], 8),
        raw_budget=round(ALLOCATION[s["name"]]["raw_budgets"][ch], 4),
        budget=ALLOCATION[s["name"]]["budgets"][ch],
    ) for ch in CHANNEL_ORDER} for s in STAGES},
    units=[dict(
        unit=u["unit"], stage=u["stage"], channel=u["ch"], target_type=u["target_type"],
        budget=round(u["budget"], 2), base_cpa=round(u["base_cpa"], 2), tolerance=u["tolerance"],
        target_cpa=round(u["target_cpa"], 2), orders=u["orders"], gmv=round(u["gmv"], 2),
        roas=round(u["roas"], 6), clicks=u["clicks"], impressions=u["impressions"],
        ctr=u["ctr"], cvr=u["cvr"],
    ) for u in UNITS],
    totals=dict(
        budget=round(TOTALS["budget"], 2), orders=TOTALS["orders"], gmv=round(TOTALS["gmv"], 2),
        clicks=TOTALS["clicks"], impressions=TOTALS["impressions"],
        weighted_cpa=round(TOTALS["cpa"], 6), roas=round(TOTALS["roas"], 6),
        first_order_contrib=round(TOTALS["first_order_contrib"], 2),
        ltv_contrib=round(TOTALS["ltv_contrib"], 2),
        ltv_net_after_ads=round(TOTALS["ltv_net_after_ads"], 2),
        ltv_retention=round(TOTALS["ltv_retention"], 6),
        inventory_cover=round(TOTALS["inventory_cover"], 6),
    ),
    competitor_rows=COMPETITOR_ROWS,
    deliverable=dict(file=deliverable_name, formula_cells=formulas, cached_formula_cells=cached),
    validation=dict(
        budget_sum=round(sum(u["budget"] for u in UNITS), 2),
        budget_sum_ok=abs(sum(u["budget"] for u in UNITS) - TOTAL_BUDGET) < 0.001,
        stage_budget_sum_ok=all(abs(sum(ALLOCATION[s["name"]]["budgets"][ch] for ch in CHANNEL_ORDER) - s["budget"]) < 0.001 for s in STAGES),
        allocation_bounds_ok=all(MIN_CHANNEL_SHARE_IN_STAGE <= ALLOCATION[s["name"]]["budgets"][ch] / s["budget"] <= MAX_CHANNEL_SHARE_IN_STAGE for s in STAGES for ch in CHANNEL_ORDER),
        cpa_caps_ok=all(u["target_cpa"] <= next(s for s in STAGES if s["name"] == u["stage"])["cpa_cap"] + 1e-9 for u in UNITS),
        stable_retention=round(STAGE_TOTALS["稳定期"]["retention"], 6),
        stable_retention_ok=STAGE_TOTALS["稳定期"]["retention"] >= STAGES[2]["retention_floor"],
        overall_retention=round(TOTALS["ltv_retention"], 6),
        inventory_cover=round(TOTALS["inventory_cover"], 6),
        inventory_ok=TOTALS["inventory_cover"] >= 1.30,
        formula_cache_ok=(formulas == cached and formulas > 0),
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
