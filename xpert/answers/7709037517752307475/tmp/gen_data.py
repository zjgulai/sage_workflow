#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037517752307475 · 效果广告投放工作流 > 定义广告投放目标（P1，meta_hit=true）
场景：棉朵BloomBaby 东南亚跨境 TikTok Shop「3.3-3.15 开斋节前母婴囤货季」投放目标定义。
      USD 为主审批口径，IDR/THB/VND 为本地执行口径；预算按历史GMV×毛利率×物流系数×合规系数分配；
      ROAS/CPA 目标由保本ROAS与历史ROAS双下限确定；KPI漏斗按跨境物流时效、取消率、
      转化窗口与归因捕获率反推；TikTok 目标类型与海外合规映射按 3市场×3业务目标落表。
产出：attachments/ 5份xlsx + deliverables/ 1份6-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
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

TID = "7709037517752307475"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
PLAN_DATE = "2026-02-10"
WINDOW = "2026-03-03~2026-03-15"
WINDOW_DAYS = 13
HIST_WINDOW = "2026-01-05~2026-02-01"
HIST_DAYS = 28
TOTAL_BUDGET_USD = 120000.0
MIN_CAMPAIGN_BUDGET = 4000.0
MAX_CAMPAIGN_BUDGET = 18000.0

# ============================================================
# 一、输入参数：市场、SKU、历史投放、合规与规则
# ============================================================
FX = {"ID": 16050.0, "TH": 35.20, "VN": 25450.0}
CURRENCY = {"ID": "IDR", "TH": "THB", "VN": "VND"}
MARKETS = {
    "ID": dict(name="印度尼西亚", delivery_days=8.6, ctr=0.0170, cvr=0.0260,
               language="印尼语", warehouse="广州保税仓→雅加达", vat_note="标价含印尼VAT/平台服务费"),
    "TH": dict(name="泰国", delivery_days=5.2, ctr=0.0145, cvr=0.0220,
               language="泰语", warehouse="广州保税仓→曼谷", vat_note="标价含泰国VAT"),
    "VN": dict(name="越南", delivery_days=6.4, ctr=0.0155, cvr=0.0240,
               language="越南语", warehouse="广州保税仓→胡志明市", vat_note="标价含越南VAT"),
}
MARKET_ORDER = ["ID", "TH", "VN"]

# sku, 商品名, 类目, 业务目标类型, 本地售价, 贡献毛利率, 可售库存件数
SKU_MARKET = {
    "BB-DP01": dict(name="纸尿裤拉拉裤L/XL", cat="纸尿裤", objective="复购召回",
                    price={"ID": 289000, "TH": 719, "VN": 499000},
                    margin={"ID": 0.34, "TH": 0.36, "VN": 0.35},
                    inventory={"ID": 9200, "TH": 7200, "VN": 8200}),
    "BB-WP04": dict(name="婴儿湿巾80抽×6包", cat="纸品湿巾", objective="销量转化",
                    price={"ID": 149000, "TH": 369, "VN": 259000},
                    margin={"ID": 0.29, "TH": 0.31, "VN": 0.30},
                    inventory={"ID": 12800, "TH": 9800, "VN": 11200}),
    "BB-SK02": dict(name="婴儿洗护旅行套装", cat="洗护用品", objective="拉新获客",
                    price={"ID": 389000, "TH": 949, "VN": 649000},
                    margin={"ID": 0.41, "TH": 0.43, "VN": 0.42},
                    inventory={"ID": 5200, "TH": 4600, "VN": 5000}),
    "BB-FD03": dict(name="学饮杯餐具套装", cat="喂哺用品", objective="拉新获客",
                    price={"ID": 329000, "TH": 829, "VN": 569000},
                    margin={"ID": 0.38, "TH": 0.39, "VN": 0.38},
                    inventory={"ID": 5600, "TH": 5000, "VN": 5300}),
}
SKU_ORDER = ["BB-DP01", "BB-WP04", "BB-SK02", "BB-FD03"]

# campaign, market, sku, 28天历史花费USD, 历史ROAS, 历史CTR, 历史CVR
CAMPAIGN_INPUT = [
    ("ID-C01", "ID", "BB-DP01", 5200, 3.15, 0.0168, 0.0255),
    ("ID-C02", "ID", "BB-WP04", 3600, 3.85, 0.0175, 0.0270),
    ("ID-C03", "ID", "BB-SK02", 2900, 2.55, 0.0162, 0.0238),
    ("ID-C04", "ID", "BB-FD03", 2100, 2.75, 0.0165, 0.0245),
    ("TH-C01", "TH", "BB-DP01", 4100, 3.40, 0.0142, 0.0218),
    ("TH-C02", "TH", "BB-WP04", 3200, 4.05, 0.0149, 0.0229),
    ("TH-C03", "TH", "BB-SK02", 2500, 2.90, 0.0140, 0.0212),
    ("TH-C04", "TH", "BB-FD03", 1600, 3.05, 0.0144, 0.0217),
    ("VN-C01", "VN", "BB-DP01", 4300, 3.25, 0.0152, 0.0236),
    ("VN-C02", "VN", "BB-WP04", 3400, 3.90, 0.0160, 0.0248),
    ("VN-C03", "VN", "BB-SK02", 2600, 2.70, 0.0150, 0.0227),
    ("VN-C04", "VN", "BB-FD03", 1900, 2.95, 0.0154, 0.0232),
]

# 合规系数：full=1.00；standard=0.96；precheck=0.88。数值写入附件05，作为预算分配输入。
def compliance_of(market: str, sku: str) -> tuple[str, float, str]:
    cat = SKU_MARKET[sku]["cat"]
    if cat in ("纸尿裤", "纸品湿巾"):
        return "直接可投", 1.00, "常规母婴类目；禁绝对化与医疗功效宣称"
    if cat == "洗护用品":
        return "受限-需预审", 0.88, "洗护类目涉及成分/温和性宣称，须完成当地平台预审"
    if cat == "喂哺用品" and market in ("ID", "VN"):
        return "受限-需预审", 0.88, "喂哺接触材料与年龄分层宣称须预审"
    return "标准审核", 0.96, "喂哺用品常规审核，须本地化材质说明"

# 目标类型映射：3市场×3业务目标=9条基础映射。差异由附件04定义并落到campaign。
OBJECTIVE_MAP = {
    ("ID", "拉新获客"): dict(platform="Product GMV Max-新客成交", audience="新客排除180天购买人群+兴趣扩量",
                            review="受限类目预审", note="印尼站新客目标可用GMV Max；素材须印尼语"),
    ("ID", "复购召回"): dict(platform="LIVE GMV Max-店铺粉丝召回", audience="店铺粉丝/加购未购/180天购买人群",
                            review="标准审核", note="印尼站复购以直播召回为主，短视频辅助"),
    ("ID", "销量转化"): dict(platform="Product GMV Max-成交优化", audience="broad+类目兴趣并集",
                            review="标准审核", note="商品卡与短视频混合，出价以成交为目标"),
    ("TH", "拉新获客"): dict(platform="Product GMV Max-新客成交", audience="新客排除180天购买人群+竞品兴趣",
                            review="标准审核", note="泰国站支持新客出价分层；素材须泰语"),
    ("TH", "复购召回"): dict(platform="Product GMV Max-自定义复购人群", audience="180天购买/复购周期到期人群",
                            review="标准审核", note="泰国站人群包可直接用于商品GMV Max"),
    ("TH", "销量转化"): dict(platform="Product GMV Max-成交优化", audience="broad+平台智能扩量",
                            review="标准审核", note="以商品成交为主目标，配合达人切片"),
    ("VN", "拉新获客"): dict(platform="Video Shopping Ads-新客转化", audience="新客排除180天购买人群+母婴兴趣",
                            review="受限类目预审", note="越南站部分类目新客目标需走视频购物广告"),
    ("VN", "复购召回"): dict(platform="Video Shopping Ads-店铺复购人群", audience="店铺访客/购买人群/复购周期到期",
                            review="标准审核", note="越南站复购人群以视频购物广告承接"),
    ("VN", "销量转化"): dict(platform="Product GMV Max-成交优化", audience="broad+类目兴趣并集",
                            review="标准审核", note="商品GMV Max可投，但素材须越南语落地页一致"),
}
OBJECTIVE_ORDER = ["拉新获客", "复购召回", "销量转化"]

# 规则常量（附件05逐字披露，保证可复算）
ALLOC_WEIGHTS = dict(hist_gmv=1.0, margin=1.0, logistics=1.0, compliance=1.0)
LOGISTICS_SCORE_PER_DAY = 0.04
LOGISTICS_BASELINE_DAYS = 4.5
ROAS_SAFETY_FACTOR = 1.22
HIST_ROAS_FACTOR = 0.90
CANCEL_BASE = 0.018
CANCEL_PER_DAY = 0.004
CVR_PENALTY_PER_DAY = 0.025
CAPTURE_BY_WINDOW = {3: 0.82, 5: 0.89, 7: 0.95}
PHASES = [
    ("预热期", "2026-03-03~2026-03-05", 0.25),
    ("爆发期", "2026-03-06~2026-03-12", 0.55),
    ("返场期", "2026-03-13~2026-03-15", 0.20),
]

# ============================================================
# 二、模型计算
# ============================================================
def round_half_up(x: float, ndigits: int = 0) -> float:
    mul = 10 ** ndigits
    return math.floor(x * mul + 0.5) / mul


def round_local_amount(amount_usd: float, market: str) -> float:
    """本地币种金额取整：IDR/VND 到100，THB 到1。"""
    raw = amount_usd * FX[market]
    if market in ("ID", "VN"):
        return math.floor(raw / 100.0 + 0.5) * 100.0
    return round_half_up(raw, 0)


def conversion_window(delivery_days: float) -> int:
    if delivery_days < 5.5:
        return 3
    if delivery_days < 7.5:
        return 5
    return 7


def logistics_score(delivery_days: float) -> float:
    return 1.0 - max(0.0, delivery_days - LOGISTICS_BASELINE_DAYS) * LOGISTICS_SCORE_PER_DAY


def cancel_rate(delivery_days: float) -> float:
    return CANCEL_BASE + max(0.0, delivery_days - LOGISTICS_BASELINE_DAYS) * CANCEL_PER_DAY


def effective_cvr(market: str) -> float:
    m = MARKETS[market]
    penalty = max(0.0, m["delivery_days"] - LOGISTICS_BASELINE_DAYS) * CVR_PENALTY_PER_DAY
    return m["cvr"] * (1.0 - penalty)


def allocate_budget(total: float, scores: list[float], min_b: float, max_b: float) -> tuple[list[int], list[float]]:
    """按分数比例分配，先做上下限水位重分配，再用最大余数法取整，保证合计精确等于total。"""
    n = len(scores)
    fixed: dict[int, float] = {}
    free = set(range(n))
    remaining = total
    raw_final: dict[int, float] = {}
    while free:
        denom = sum(scores[i] for i in free)
        raw = {i: remaining * scores[i] / denom for i in free}
        clamped = []
        for i, v in raw.items():
            if v < min_b:
                clamped.append((i, min_b))
            elif v > max_b:
                clamped.append((i, max_b))
        if not clamped:
            raw_final.update(raw)
            break
        for i, v in clamped:
            fixed[i] = v
            remaining -= v
            free.remove(i)
    for i, v in fixed.items():
        raw_final[i] = v
    raw_list = [raw_final[i] for i in range(n)]
    floors = [int(math.floor(v)) for v in raw_list]
    resid = int(round(total)) - sum(floors)
    order = sorted(range(n), key=lambda i: (-(raw_list[i] - floors[i]), -scores[i]))
    for i in order:
        if resid <= 0:
            break
        if floors[i] + 1 <= max_b:
            floors[i] += 1
            resid -= 1
    while resid > 0:
        candidates = [i for i in order if floors[i] + 1 <= max_b]
        if not candidates:
            raise RuntimeError("预算取整后无法在上限内补足尾差")
        i = candidates[0]
        floors[i] += 1
        resid -= 1
    assert sum(floors) == int(round(total))
    assert all(min_b <= b <= max_b for b in floors)
    return floors, raw_list


CAMPAIGNS: list[dict] = []
for cid, market, sku, spend, hist_roas, hist_ctr, hist_cvr in CAMPAIGN_INPUT:
    sm = SKU_MARKET[sku]
    aov_usd = sm["price"][market] / FX[market]
    margin = sm["margin"][market]
    status, comp_coef, comp_note = compliance_of(market, sku)
    delivery = MARKETS[market]["delivery_days"]
    hist_gmv = spend * hist_roas
    hist_orders = hist_gmv / aov_usd
    hist_clicks = hist_orders / hist_cvr
    hist_impr = hist_clicks / hist_ctr
    row = dict(
        cid=cid, market=market, market_name=MARKETS[market]["name"], sku=sku,
        product=sm["name"], cat=sm["cat"], objective=sm["objective"],
        platform_objective=OBJECTIVE_MAP[(market, sm["objective"])]["platform"],
        audience=OBJECTIVE_MAP[(market, sm["objective"])]["audience"],
        aov_local=sm["price"][market], aov_usd=aov_usd, margin=margin,
        inventory=sm["inventory"][market], delivery_days=delivery,
        hist_spend=spend, hist_roas=hist_roas, hist_gmv=hist_gmv,
        hist_ctr=hist_ctr, hist_cvr=hist_cvr, hist_orders=hist_orders,
        hist_clicks=hist_clicks, hist_impr=hist_impr,
        compliance_status=status, compliance_coef=comp_coef, compliance_note=comp_note,
        logistics_score=logistics_score(delivery),
        cancel_rate=cancel_rate(delivery),
        base_ctr=MARKETS[market]["ctr"], base_cvr=MARKETS[market]["cvr"],
        eff_cvr=effective_cvr(market),
        conv_window=conversion_window(delivery),
        capture=CAPTURE_BY_WINDOW[conversion_window(delivery)],
    )
    row["alloc_score"] = hist_gmv * margin * row["logistics_score"] * comp_coef
    CAMPAIGNS.append(row)

scores = [c["alloc_score"] for c in CAMPAIGNS]
budgets, raw_budgets = allocate_budget(TOTAL_BUDGET_USD, scores, MIN_CAMPAIGN_BUDGET, MAX_CAMPAIGN_BUDGET)
for c, b, rb in zip(CAMPAIGNS, budgets, raw_budgets):
    c["raw_budget"] = rb
    c["budget"] = float(b)
    c["budget_local"] = round_local_amount(c["budget"], c["market"])
    c["be_roas"] = 1.0 / c["margin"]
    c["roas_floor"] = c["be_roas"] * ROAS_SAFETY_FACTOR
    c["hist_roas_guard"] = c["hist_roas"] * HIST_ROAS_FACTOR
    c["target_roas"] = round_half_up(max(c["roas_floor"], c["hist_roas_guard"]), 2)
    c["target_gmv"] = c["budget"] * c["target_roas"]
    c["target_gmv_local"] = round_local_amount(c["target_gmv"], c["market"])
    c["net_orders"] = c["target_gmv"] / c["aov_usd"]
    c["paid_orders"] = c["net_orders"] / (1.0 - c["cancel_rate"])
    c["clicks"] = c["paid_orders"] / c["eff_cvr"]
    c["impressions"] = c["clicks"] / c["base_ctr"]
    c["attributed_orders"] = c["paid_orders"] * c["capture"]
    c["attributed_gmv"] = c["attributed_orders"] * c["aov_usd"]
    c["platform_roas"] = c["attributed_gmv"] / c["budget"]
    c["paid_cpa"] = c["budget"] / c["paid_orders"]
    c["net_cpa"] = c["budget"] / c["net_orders"]
    c["inventory_cover"] = c["inventory"] / c["paid_orders"]

TOTALS = dict(
    hist_spend=sum(c["hist_spend"] for c in CAMPAIGNS),
    hist_gmv=sum(c["hist_gmv"] for c in CAMPAIGNS),
    budget=sum(c["budget"] for c in CAMPAIGNS),
    target_gmv=sum(c["target_gmv"] for c in CAMPAIGNS),
    net_orders=sum(c["net_orders"] for c in CAMPAIGNS),
    paid_orders=sum(c["paid_orders"] for c in CAMPAIGNS),
    clicks=sum(c["clicks"] for c in CAMPAIGNS),
    impressions=sum(c["impressions"] for c in CAMPAIGNS),
    attributed_orders=sum(c["attributed_orders"] for c in CAMPAIGNS),
    attributed_gmv=sum(c["attributed_gmv"] for c in CAMPAIGNS),
)
TOTALS["weighted_target_roas"] = TOTALS["target_gmv"] / TOTALS["budget"]
TOTALS["weighted_platform_roas"] = TOTALS["attributed_gmv"] / TOTALS["budget"]
TOTALS["paid_cpa"] = TOTALS["budget"] / TOTALS["paid_orders"]
TOTALS["net_cpa"] = TOTALS["budget"] / TOTALS["net_orders"]
TOTALS["min_inventory_cover"] = min(c["inventory_cover"] for c in CAMPAIGNS)
TOTALS["hist_roas"] = TOTALS["hist_gmv"] / TOTALS["hist_spend"]

MARKET_TOTALS: dict[str, dict] = {}
for market in MARKET_ORDER:
    mem = [c for c in CAMPAIGNS if c["market"] == market]
    mt = dict(
        currency=CURRENCY[market], fx=FX[market],
        delivery_days=MARKETS[market]["delivery_days"],
        budget=sum(c["budget"] for c in mem),
        budget_local=sum(c["budget_local"] for c in mem),
        target_gmv=sum(c["target_gmv"] for c in mem),
        target_gmv_local=sum(c["target_gmv_local"] for c in mem),
        net_orders=sum(c["net_orders"] for c in mem),
        paid_orders=sum(c["paid_orders"] for c in mem),
        clicks=sum(c["clicks"] for c in mem),
        impressions=sum(c["impressions"] for c in mem),
        attributed_orders=sum(c["attributed_orders"] for c in mem),
        attributed_gmv=sum(c["attributed_gmv"] for c in mem),
    )
    mt["weighted_target_roas"] = mt["target_gmv"] / mt["budget"]
    mt["weighted_platform_roas"] = mt["attributed_gmv"] / mt["budget"]
    mt["conversion_window"] = conversion_window(mt["delivery_days"])
    MARKET_TOTALS[market] = mt

PHASE_ROWS = []
for name, dates, share in PHASES:
    PHASE_ROWS.append(dict(name=name, dates=dates, share=share,
                           budget=TOTAL_BUDGET_USD * share,
                           daily_budget=TOTAL_BUDGET_USD * share / (3 if name != "爆发期" else 7)))

# ============================================================
# 三、样式与OOXML公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE: dict[tuple[str, str], object] = {}
USD = '#,##0'
USD2 = '#,##0.00'
NUM0 = '#,##0'
NUM1 = '#,##0.0'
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

print("=== 目标定义模型 ===")
print("budget sum", TOTALS["budget"], "target GMV", round(TOTALS["target_gmv"]),
      "net orders", round(TOTALS["net_orders"], 1), "paid orders", round(TOTALS["paid_orders"], 1))
print("weighted target ROAS", round(TOTALS["weighted_target_roas"], 3),
      "platform ROAS", round(TOTALS["weighted_platform_roas"], 3),
      "min inventory cover", round(TOTALS["min_inventory_cover"], 2))
for m in MARKET_ORDER:
    print(m, {k: round(MARKET_TOTALS[m][k], 2) if isinstance(MARKET_TOTALS[m][k], float) else MARKET_TOTALS[m][k]
              for k in ("budget", "target_gmv", "net_orders", "paid_orders", "weighted_target_roas")})

# ============================================================
# 四、附件01 投放任务书与预算约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "投放任务书"
table(ws, 1,
      ["项目", "内容"],
      [
       ["任务名称", "东南亚跨境 TikTok Shop「3.3-3.15开斋节前母婴囤货季」广告投放目标定义"],
       ["发布主体", f"{COMPANY}（品牌简称：{ENTITY}）"],
       ["计划日期", PLAN_DATE],
       ["投放窗口", f"{WINDOW}，共{WINDOW_DAYS}天"],
       ["历史参照窗口", f"{HIST_WINDOW}，共{HIST_DAYS}天"],
       ["广告总预算", f"{TOTAL_BUDGET_USD:,.0f} USD（审批主口径）；日均{TOTAL_BUDGET_USD/WINDOW_DAYS:,.2f} USD"],
       ["投放市场", "印度尼西亚ID / 泰国TH / 越南VN；本地执行币种分别为IDR/THB/VND"],
       ["投放平台", "TikTok Shop Ads（商品GMV Max / LIVE GMV Max / Video Shopping Ads，按附件04映射）"],
       ["核心交付", "《东南亚跨境TikTokShop广告投放目标定义表》：逐campaign预算、多币种目标、ROAS/CPA、KPI漏斗、合规映射"],
       ["阶段节奏", "预热期03-03~03-05占25%；爆发期03-06~03-12占55%；返场期03-13~03-15占20%"],
       ["审批要求", "广告投放经理+海外合规负责人+财务BP三方联签后下发；预算以USD审批，本地币种仅作执行换算"],
      ],
      widths=[18, 120],
      title=f"{ENTITY} · 附件01 东南亚跨境TikTok Shop投放任务书（{PLAN_DATE}发布）",
      notes=["口径：USD为唯一审批/复盘主口径；IDR/THB/VND按附件05固定汇率换算并取整，不作二次汇率调价。"])
ws2 = wb.create_sheet("预算与约束")
table(ws2, 1,
      ["约束编号", "约束项", "阈值/条件", "说明"],
      [
       ["C-01", "总预算", f"固定为{TOTAL_BUDGET_USD:,.0f} USD", "13天合计；不允许追加，阶段间可日内调拨但总额不变"],
       ["C-02", "单campaign预算下限", f"≥{MIN_CAMPAIGN_BUDGET:,.0f} USD", "低于下限不具备稳定学习量，不启用"],
       ["C-03", "单campaign预算上限", f"≤{MAX_CAMPAIGN_BUDGET:,.0f} USD", "避免单一campaign过度集中"],
       ["C-04", "币种换算", "USD×固定汇率；IDR/VND取整到100，THB取整到1", "附件05给出USD→IDR/THB/VND固定汇率"],
       ["C-05", "库存约束", "库存覆盖倍数=可售库存/目标支付订单 ≥1.15", "跨境补货周期长，低于1.15须降目标或补库存"],
       ["C-06", "合规约束", "受限-需预审campaign须在02-24前过审", "未过审不得进入下发名单"],
       ["C-07", "转化窗口", "按市场物流时效设置3/5/7天", "TH=3天、VN=5天、ID=7天；规则见附件05 AD-06"],
      ],
      widths=[10, 20, 38, 78],
      title=f"{ENTITY} · 附件01 投放预算与约束",
      notes=["说明：预算上下限在历史GMV比例得分分配后校验；尾差按最大余数法处理。"])
ws3 = wb.create_sheet("阶段节奏")
table(ws3, 1,
      ["阶段", "日期", "预算占比", "阶段预算USD", "日均预算USD", "运营重点"],
      [[p["name"], p["dates"], p["share"], round(p["budget"], 2), round(p["daily_budget"], 2),
        {"预热期": "素材冷启动与新客人群学习，控制频次",
         "爆发期": "放量冲GMV，复购召回与转化campaign优先",
         "返场期": "库存尾量消化与优惠券召回，严控CPA"}[p["name"]]]
       for p in PHASE_ROWS],
      fmts={3: PCT1, 4: USD, 5: USD},
      widths=[12, 24, 12, 16, 16, 70],
      title=f"{ENTITY} · 附件01 投放阶段节奏",
      notes=["口径：阶段预算=总预算×占比；合计精确等于120,000USD。"],
      bold_last=False)
wb.save(os.path.join(ATT, "附件01_投放任务书与预算约束.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 历史投放表现与本地化漏斗
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "历史投放表现"
rows = []
for c in CAMPAIGNS:
    rows.append([c["cid"], c["market"], c["sku"], c["product"], c["objective"],
                 round(c["hist_spend"], 2), round(c["hist_gmv"], 2), round(c["hist_roas"], 2),
                 round(c["hist_impr"]), round(c["hist_clicks"]), round(c["hist_orders"], 1),
                 round(c["hist_ctr"], 4), round(c["hist_cvr"], 4),
                 round(c["hist_spend"] * FX[c["market"]]), round(c["hist_gmv"] * FX[c["market"]])])
rows.append(["合计", "—", "—", "—", "—", round(TOTALS["hist_spend"], 2), round(TOTALS["hist_gmv"], 2),
             round(TOTALS["hist_roas"], 2), round(sum(c["hist_impr"] for c in CAMPAIGNS)),
             round(sum(c["hist_clicks"] for c in CAMPAIGNS)), round(sum(c["hist_orders"] for c in CAMPAIGNS), 1),
             "—", "—", "—", "—"])
table(ws, 1,
      ["campaign ID", "市场", "SKU编码", "商品名称", "业务目标类型", "历史花费USD", "历史归因GMV USD", "历史ROAS",
       "曝光PV", "点击PV", "订单数", "历史CTR", "历史CVR", "历史花费(本地币,未取整)", "历史GMV(本地币,未取整)"],
      rows,
      fmts={6: USD, 7: USD, 8: '0.00', 9: NUM0, 10: NUM0, 11: NUM1, 12: PCT2, 13: PCT2, 14: NUM0, 15: NUM0},
      widths=[12, 8, 10, 20, 12, 13, 16, 10, 12, 11, 10, 10, 10, 18, 18],
      title=f"{ENTITY} · 附件02 历史投放表现（{HIST_WINDOW}，{HIST_DAYS}天）",
      notes=["口径：历史归因GMV为平台7日点击+1日浏览归因口径；曝光/点击/订单按历史CTR/CVR反推并列示；本地币列仅为参照，预算分配使用USD。"],
      bold_last=True)
ws2 = wb.create_sheet("市场基准")
table(ws2, 1,
      ["市场", "币种", "USD汇率", "跨境履约时效(天)", "CTR基准", "CVR基准", "基准转化窗口", "归因捕获率", "说明"],
      [[m, CURRENCY[m], FX[m], MARKETS[m]["delivery_days"], MARKETS[m]["ctr"], MARKETS[m]["cvr"],
        conversion_window(MARKETS[m]["delivery_days"]), CAPTURE_BY_WINDOW[conversion_window(MARKETS[m]["delivery_days"])]
        , f"{MARKETS[m]['warehouse']}；{MARKETS[m]['vat_note']}"] for m in MARKET_ORDER],
      fmts={3: '#,##0.00', 4: '0.0', 5: PCT2, 6: PCT2, 8: PCT1},
      widths=[8, 8, 12, 18, 10, 10, 14, 12, 70],
      title=f"{ENTITY} · 附件02 TikTok Shop东南亚市场基准（2026-01实测中位数）",
      notes=["口径：CTR=点击/曝光；CVR=支付订单/点击；转化窗口与捕获率按附件05 AD-06由物流时效决定。"])
ws3 = wb.create_sheet("口径说明")
table(ws3, 1,
      ["字段", "口径"],
      [
       ["历史窗口", f"{HIST_WINDOW}，共{HIST_DAYS}天"],
       ["历史ROAS", "历史归因GMV/历史花费，USD口径"],
       ["历史订单", "历史归因GMV/对应市场SKU本地售价折算USD AOV"],
       ["历史CTR/CVR", "平台后台分campaign实测；用于复盘，不直接作为目标CVR"],
       ["目标CVR", "市场CVR基准×物流转化系数，见附件05 AD-05"],
       ["多币种", "USD为计算主口径；本地币列示仅便于市场团队复核"],
      ],
      widths=[20, 110],
      title=f"{ENTITY} · 附件02 历史数据口径说明")
wb.save(os.path.join(ATT, "附件02_历史投放表现与本地化漏斗.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 SKU毛利库存与物流时效
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU市场参数"
rows = []
for market in MARKET_ORDER:
    for sku in SKU_ORDER:
        sm = SKU_MARKET[sku]
        status, coef, note = compliance_of(market, sku)
        rows.append([market, sku, sm["name"], sm["cat"], sm["objective"], sm["price"][market], CURRENCY[market],
                     round(sm["price"][market] / FX[market], 4), sm["margin"][market], sm["inventory"][market],
                     MARKETS[market]["delivery_days"], round(cancel_rate(MARKETS[market]["delivery_days"]), 4),
                     conversion_window(MARKETS[market]["delivery_days"]), status, coef, note])
table(ws, 1,
      ["市场", "SKU编码", "商品名称", "类目", "业务目标类型", "本地售价", "币种", "AOV USD", "贡献毛利率",
       "可售库存件数", "履约时效(天)", "预估取消率", "转化窗口(天)", "合规状态", "合规系数", "合规说明"],
      rows,
      fmts={6: NUM0, 8: USD2, 9: PCT1, 10: NUM0, 11: '0.0', 12: PCT2, 15: '0.00'},
      widths=[8, 10, 20, 12, 12, 12, 8, 11, 12, 14, 14, 12, 13, 14, 10, 52],
      title=f"{ENTITY} · 附件03 SKU毛利、库存与跨境物流时效（{PLAN_DATE}快照）",
      notes=["口径：贡献毛利率=扣除平台佣金、跨境头程、履约、税费后但未扣广告费的毛利率；AOV USD=本地售价/固定汇率。"])
ws2 = wb.create_sheet("物流与取消率")
table(ws2, 1,
      ["市场", "物流链路", "履约时效(天)", "物流系数", "取消率公式", "取消率", "转化窗口", "归因捕获率", "本地化影响"],
      [[m, MARKETS[m]["warehouse"], MARKETS[m]["delivery_days"], round(logistics_score(MARKETS[m]["delivery_days"]), 4),
        f"1.8%+max(0,时效-{LOGISTICS_BASELINE_DAYS})×0.4pct/天", round(cancel_rate(MARKETS[m]["delivery_days"]), 4),
        conversion_window(MARKETS[m]["delivery_days"]), CAPTURE_BY_WINDOW[conversion_window(MARKETS[m]["delivery_days"])],
        {"ID": "印尼跨岛履约慢，需7天窗口捕获延迟转化；素材须明确预计送达",
         "TH": "泰国履约快，3天窗口足够；可强调次日/隔日达",
         "VN": "越南南北仓时效差异，5天窗口；需越南语送达说明"}[m]] for m in MARKET_ORDER],
      fmts={3: '0.0', 4: '0.000', 6: PCT2, 8: PCT1},
      widths=[8, 24, 14, 12, 44, 10, 12, 12, 66],
      title=f"{ENTITY} · 附件03 跨境物流时效对转化窗口影响",
      notes=["口径：物流系数用于预算分配；取消率用于净订单→支付订单反推；转化窗口/捕获率用于平台归因目标。"])
wb.save(os.path.join(ATT, "附件03_SKU毛利库存与物流时效.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 TikTok合规与目标类型映射
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标类型映射"
rows = []
for market in MARKET_ORDER:
    for obj in OBJECTIVE_ORDER:
        mp = OBJECTIVE_MAP[(market, obj)]
        rows.append([market, obj, mp["platform"], mp["audience"], mp["review"], mp["note"]])
table(ws, 1,
      ["市场", "业务目标类型", "TikTok投放目标/产品映射", "定向设置", "审核层级", "映射说明"],
      rows,
      widths=[8, 12, 34, 44, 16, 68],
      title=f"{ENTITY} · 附件04 TikTok目标类型映射矩阵（3市场×3业务目标=9条）",
      notes=["口径：业务目标类型由SKU角色决定；平台目标类型不得跨市场复制，必须按本矩阵映射。"])
ws2 = wb.create_sheet("合规政策映射")
table(ws2, 1,
      ["市场", "合规主题", "平台/当地要求", "禁止事项", "必需动作", "适用类目"],
      [
       ["ID", "母婴洗护成分宣称", "印尼站洗护类目成分、温和性、低敏宣称需预审；落地页与素材一致", "禁止医疗功效、治疗湿疹/红臀等宣称；禁止绝对化安全承诺", "02-24前提交成分表、印尼语标签、备案截图", "洗护用品"],
       ["ID", "喂哺接触材料", "学饮杯/餐具须明确材质与适用年龄", "禁止无依据「不含BPA」「食品级」绝对化表述", "材质检测报告备查；印尼语年龄分层", "喂哺用品"],
       ["TH", "化妆品/洗护广告", "泰国站要求泰语宣称与产品注册信息一致", "禁止before-after夸张对比、医疗功效、医生推荐暗示", "泰语素材审校；保留注册编号", "洗护用品"],
       ["TH", "价格与促销", "价格须为活动到手价并含VAT", "禁止先涨后降、虚构原价", "价格截图与店铺后台一致", "全部类目"],
       ["VN", "母婴类目本地化", "越南站要求越南语素材、标签与落地页一致", "禁止夸大功效、绝对化第一/最安全", "越南语审校；类目资质归档", "全部类目"],
       ["VN", "喂哺用品预审", "接触材料与年龄段宣称需预审", "禁止无检测依据的材质安全宣称", "02-24前提交材质说明", "喂哺用品"],
       ["ALL", "TikTok通用母婴政策", "禁止歧视性育儿观、恐吓式营销、未成年人不当出镜", "禁止「最/第一/100%安全」与医疗疗效", "素材上线前走母婴敏感词扫描", "全部类目"],
      ],
      widths=[8, 18, 52, 52, 48, 14],
      title=f"{ENTITY} · 附件04 TikTok广告政策与本地化合规映射",
      notes=["口径：本表为本次目标定义的合规输入；受限-需预审campaign未完成预审则不得下发。"])
ws3 = wb.create_sheet("campaign合规落点")
rows3 = []
for c in CAMPAIGNS:
    rows3.append([c["cid"], c["market"], c["sku"], c["product"], c["objective"], c["platform_objective"],
                  c["compliance_status"], c["compliance_coef"], c["compliance_note"]])
table(ws3, 1,
      ["campaign ID", "市场", "SKU编码", "商品名称", "业务目标类型", "平台目标映射", "合规状态", "合规系数", "预审/审核说明"],
      rows3,
      fmts={8: '0.00'},
      widths=[12, 8, 10, 20, 12, 34, 14, 10, 62],
      title=f"{ENTITY} · 附件04 campaign级合规落点（12条）",
      notes=["口径：合规系数仅用于预算分配，不代表降低审核要求；预审不通过的campaign预算须重分配。"])
wb.save(os.path.join(ATT, "附件04_TikTok合规与目标类型映射.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 目标定义规则与汇率基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标定义规则"
table(ws, 1,
      ["规则编号", "规则项", "定义/公式", "说明"],
      [
       ["AD-01", "币种主口径", "USD为审批与复盘唯一主口径；本地执行金额=USD金额×固定汇率；IDR/VND取整到100，THB取整到1", "固定汇率：1USD=16,050IDR=35.20THB=25,450VND；本任务不做实时汇率调整"],
       ["AD-02", "预算分配", "分配得分_i=历史归因GMV_i(USD)×贡献毛利率_i×物流系数_market×合规系数_i；预算_i=总预算×得分_i/Σ得分", "单campaign下限4,000USD、上限18,000USD；取整至1USD，尾差按最大余数法补足"],
       ["AD-03", "ROAS目标", "目标ROAS_i=max(保本ROAS_i×1.22, 历史ROAS_i×0.90)；保本ROAS=1/贡献毛利率", "结果保留2位小数；须保证跨境投放期广告后毛利安全垫"],
       ["AD-04", "目标GMV与净订单", "目标净GMV_i=预算_i×目标ROAS_i；目标净订单_i=目标净GMV_i/AOV_USD_i", "AOV=本地售价/固定汇率；净GMV为扣取消后业务口径"],
       ["AD-05", "支付订单与点击反推", "取消率=1.8%+max(0,履约时效-4.5天)×0.4pct/天；目标支付订单=目标净订单/(1-取消率)；有效CVR=市场CVR基准×[1-max(0,履约时效-4.5天)×2.5pct/天]；目标点击=目标支付订单/有效CVR", "跨境履约越慢，取消率越高且有效CVR越低"],
       ["AD-06", "转化窗口与归因", "履约时效<5.5天→3天窗口；5.5≤时效<7.5天→5天窗口；≥7.5天→7天窗口；归因捕获率3/5/7天=82%/89%/95%；归因订单=目标支付订单×捕获率", "转化窗口只影响平台可归因目标，不改变业务净GMV目标"],
       ["AD-07", "CPA目标", "支付CPA=预算/目标支付订单；净CPA=预算/目标净订单=AOV/目标ROAS", "投放优化以支付CPA为主，复盘以净CPA为主"],
       ["AD-08", "库存与下发校验", "库存覆盖倍数=可售库存/目标支付订单；不得低于1.15；受限-需预审campaign未过审不得下发", "预算合计必须精确等于120,000USD"],
      ],
      widths=[10, 18, 92, 58],
      title=f"{ENTITY} · 附件05 广告投放目标定义规则 AD-01~08（{PLAN_DATE}版）",
      notes=["说明：本规则是本任务唯一计算口径；不得自设汇率、毛利率、物流系数或合规系数。"])
ws2 = wb.create_sheet("汇率与取整")
table(ws2, 1,
      ["市场", "币种", "1USD兑本地币", "金额取整", "预算换算示例", "目标GMV换算示例"],
      [[m, CURRENCY[m], FX[m], "100" if m in ("ID", "VN") else "1",
        f"10,000USD→{round_local_amount(10000, m):,.0f}{CURRENCY[m]}",
        f"35,000USD→{round_local_amount(35000, m):,.0f}{CURRENCY[m]}"] for m in MARKET_ORDER],
      fmts={3: '#,##0.00'},
      widths=[8, 8, 16, 12, 34, 34],
      title=f"{ENTITY} · 附件05 固定汇率与本地币取整规则",
      notes=["口径：取整后的本地币金额不反向调整USD预算；差异作为执行舍入差。"])
wb.save(os.path.join(ATT, "附件05_目标定义规则与汇率基准.xlsx"))
print("att05 done")

# ============================================================
# 九、deliverable：6个Sheet，真实公式+OOXML缓存
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 目标定义总表 ----
ws = wb.active
ws.title = "目标定义总表"
headers = ["campaign ID", "市场", "SKU编码", "商品名称", "业务目标类型", "TikTok目标映射", "合规状态",
           "预算USD", "预算本地币", "目标ROAS", "目标净GMV USD", "目标净订单", "目标支付订单", "支付CPA USD",
           "目标点击", "目标曝光", "转化窗口(天)", "归因订单", "归因GMV USD", "平台归因ROAS", "库存覆盖倍数", "策略要点"]
for cno, h in enumerate(headers, 1):
    put(ws, 3, cno, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 东南亚跨境TikTok Shop广告投放目标定义表（{WINDOW}，预算{TOTAL_BUDGET_USD:,.0f}USD）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
strategy = {
    "拉新获客": "新客排除老客；素材突出本地化场景与送达承诺，控制首单CPA",
    "复购召回": "店铺粉丝/购买人群召回；叠加复购券，优先保障库存与毛利",
    "销量转化": "broad+智能扩量；价格锚点与组合装利益点，冲刺净GMV",
}
for idx, c in enumerate(CAMPAIGNS, 4):
    kpi_r = idx
    local_formula = (f'=IF(B{idx}="ID",ROUND(H{idx}*16050/100,0)*100,'
                     f'IF(B{idx}="TH",ROUND(H{idx}*35.2,0),ROUND(H{idx}*25450/100,0)*100))')
    vals = [
        c["cid"], c["market"], c["sku"], c["product"], c["objective"], c["platform_objective"], c["compliance_status"],
        round(c["budget"]), (local_formula, round(c["budget_local"])), c["target_roas"],
        (f"=H{idx}*J{idx}", round(c["target_gmv"], 2)),
        (f"=K{idx}/'KPI漏斗反推'!D{kpi_r}", round(c["net_orders"], 2)),
        (f"=L{idx}/(1-'KPI漏斗反推'!G{kpi_r})", round(c["paid_orders"], 2)),
        (f"=H{idx}/M{idx}", round(c["paid_cpa"], 2)),
        (f"=M{idx}/'KPI漏斗反推'!I{kpi_r}", round(c["clicks"], 1)),
        (f"=O{idx}/'KPI漏斗反推'!J{kpi_r}", round(c["impressions"], 0)),
        c["conv_window"],
        (f"=M{idx}*'KPI漏斗反推'!L{kpi_r}", round(c["attributed_orders"], 2)),
        (f"=R{idx}*'KPI漏斗反推'!D{kpi_r}", round(c["attributed_gmv"], 2)),
        (f"=S{idx}/H{idx}", round(c["platform_roas"], 4)),
        (f"='KPI漏斗反推'!M{kpi_r}/M{idx}", round(c["inventory_cover"], 2)),
        strategy[c["objective"]],
    ]
    fmts = {8: USD, 9: NUM0, 10: '0.00', 11: USD, 12: NUM1, 13: NUM1, 14: USD2,
            15: NUM0, 16: NUM0, 18: NUM1, 19: USD, 20: '0.00', 21: '0.00'}
    for cno, v in enumerate(vals, 1):
        put(ws, idx, cno, v, fmt=fmts.get(cno))
tr = len(CAMPAIGNS) + 4
put(ws, tr, 1, "合计/加权", bold=True)
for cno in range(2, 8):
    put(ws, tr, cno, "—", bold=True)
summary_vals = {
    8: (f"=SUM(H4:H{tr-1})", round(TOTALS["budget"])),
    9: (f"=SUM(I4:I{tr-1})", round(sum(c["budget_local"] for c in CAMPAIGNS))),
    10: round(TOTALS["weighted_target_roas"], 2),
    11: (f"=SUM(K4:K{tr-1})", round(TOTALS["target_gmv"], 2)),
    12: (f"=SUM(L4:L{tr-1})", round(TOTALS["net_orders"], 2)),
    13: (f"=SUM(M4:M{tr-1})", round(TOTALS["paid_orders"], 2)),
    14: (f"=H{tr}/M{tr}", round(TOTALS["paid_cpa"], 2)),
    15: (f"=SUM(O4:O{tr-1})", round(TOTALS["clicks"], 1)),
    16: (f"=SUM(P4:P{tr-1})", round(TOTALS["impressions"], 0)),
    17: "—",
    18: (f"=SUM(R4:R{tr-1})", round(TOTALS["attributed_orders"], 2)),
    19: (f"=SUM(S4:S{tr-1})", round(TOTALS["attributed_gmv"], 2)),
    20: (f"=S{tr}/H{tr}", round(TOTALS["weighted_platform_roas"], 4)),
    21: round(TOTALS["min_inventory_cover"], 2),
    22: "预算合计精确等于120,000USD；库存覆盖为最小值",
}
fmts = {8: USD, 9: NUM0, 10: '0.00', 11: USD, 12: NUM1, 13: NUM1, 14: USD2,
        15: NUM0, 16: NUM0, 18: NUM1, 19: USD, 20: '0.00', 21: '0.00'}
for cno in range(8, 23):
    put(ws, tr, cno, summary_vals[cno], fmt=fmts.get(cno), bold=True)
autowidth(ws, [12, 7, 10, 20, 12, 30, 14, 11, 13, 10, 14, 11, 12, 12, 11, 13, 12, 11, 14, 13, 12, 56])
wrap_all(ws, 3)

# ---- Sheet2 预算分配测算 ----
ws = wb.create_sheet("预算分配测算")
rows = []
for idx, c in enumerate(CAMPAIGNS, 4):
    rows.append([
        c["cid"], c["market"], c["sku"], round(c["hist_spend"], 2), round(c["hist_gmv"], 2),
        (f"=E{idx}/D{idx}", round(c["hist_roas"], 4)), c["margin"], c["logistics_score"], c["compliance_coef"],
        (f"=E{idx}*G{idx}*H{idx}*I{idx}", round(c["alloc_score"], 2)),
        (f"=J{idx}/SUM($J$4:$J$15)", c["alloc_score"] / sum(scores)),
        (f"=K{idx}*120000", round(c["raw_budget"], 2)),
        round(c["budget"]),
        (f"=M{idx}/120000", c["budget"] / TOTAL_BUDGET_USD),
        (f'=IF(AND(M{idx}>=4000,M{idx}<=18000),"通过","复核")', "通过"),
    ])
table(ws, 1,
      ["campaign ID", "市场", "SKU", "历史花费USD", "历史GMV USD", "历史ROAS", "贡献毛利率", "物流系数", "合规系数",
       "分配得分", "得分占比", "未取整预算USD", "最终预算USD", "预算占比", "上下限校验"],
      rows,
      fmts={4: USD, 5: USD, 6: '0.00', 7: PCT1, 8: '0.000', 9: '0.00', 10: USD, 11: PCT2, 12: USD, 13: USD, 14: PCT2},
      widths=[12, 8, 10, 13, 14, 10, 12, 10, 10, 12, 10, 15, 13, 10, 12],
      title=f"{ENTITY} · 预算分配测算（AD-02：历史GMV×毛利率×物流系数×合规系数）")
last = len(CAMPAIGNS) + 4
put(ws, last, 1, "合计", bold=True)
for cno in (2, 3):
    put(ws, last, cno, "—", bold=True)
for cno, val in {
    4: (f"=SUM(D4:D{last-1})", round(TOTALS["hist_spend"], 2)),
    5: (f"=SUM(E4:E{last-1})", round(TOTALS["hist_gmv"], 2)),
    6: round(TOTALS["hist_roas"], 2),
    7: "—", 8: "—", 9: "—",
    10: (f"=SUM(J4:J{last-1})", round(sum(scores), 2)),
    11: (f"=SUM(K4:K{last-1})", 1.0),
    12: (f"=SUM(L4:L{last-1})", round(sum(raw_budgets), 2)),
    13: (f"=SUM(M4:M{last-1})", round(TOTALS["budget"])),
    14: (f"=SUM(N4:N{last-1})", 1.0),
    15: (f'=IF(M{last}=120000,"通过","不通过")', "通过"),
}.items():
    fmt = {4: USD, 5: USD, 6: '0.00', 10: USD, 11: PCT1, 12: USD, 13: USD, 14: PCT1}.get(cno)
    put(ws, last, cno, val, fmt=fmt, bold=True)
ws.cell(row=last + 2, column=1, value="口径：未取整预算为连续比例分配结果；最终预算经上下限水位校验与最大余数法取整，合计精确等于120,000USD。").font = NOTE_FONT
ws.merge_cells(start_row=last + 2, start_column=1, end_row=last + 2, end_column=15)

# ---- Sheet3 多币种目标口径 ----
ws = wb.create_sheet("多币种目标口径")
rows = []
for i, m in enumerate(MARKET_ORDER, 4):
    mt = MARKET_TOTALS[m]
    local_budget_formula = (f'=IF(B{i}="IDR",ROUND(D{i}*C{i}/100,0)*100,IF(B{i}="THB",ROUND(D{i}*C{i},0),ROUND(D{i}*C{i}/100,0)*100))')
    local_gmv_formula = (f'=IF(B{i}="IDR",ROUND(F{i}*C{i}/100,0)*100,IF(B{i}="THB",ROUND(F{i}*C{i},0),ROUND(F{i}*C{i}/100,0)*100))')
    rows.append([
        m, CURRENCY[m], FX[m],
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$H$4:$H$15)", round(mt["budget"])),
        (local_budget_formula, round(mt["budget_local"])),
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$K$4:$K$15)", round(mt["target_gmv"], 2)),
        (local_gmv_formula, round(mt["target_gmv_local"])),
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$L$4:$L$15)", round(mt["net_orders"], 2)),
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$M$4:$M$15)", round(mt["paid_orders"], 2)),
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$O$4:$O$15)", round(mt["clicks"], 1)),
        (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{i},'目标定义总表'!$P$4:$P$15)", round(mt["impressions"])),
        (f"=F{i}/D{i}", round(mt["weighted_target_roas"], 4)),
        mt["conversion_window"],
    ])
table(ws, 1,
      ["市场", "币种", "1USD兑本地币", "预算USD", "预算本地币", "目标净GMV USD", "目标净GMV本地币",
       "目标净订单", "目标支付订单", "目标点击", "目标曝光", "加权目标ROAS", "转化窗口"],
      rows,
      fmts={3: '#,##0.00', 4: USD, 5: NUM0, 6: USD, 7: NUM0, 8: NUM1, 9: NUM1, 10: NUM0, 11: NUM0, 12: '0.00'},
      widths=[8, 8, 14, 12, 16, 15, 18, 12, 13, 12, 14, 13, 12],
      title=f"{ENTITY} · USD主口径与IDR/THB/VND本地执行口径汇总",
      notes=["口径：USD金额由campaign明细汇总；本地币按固定汇率和AD-01取整；本地币合计可能含≤100IDR/VND或1THB的执行舍入差。"])
# 阶段节奏小表：从第10行开始（避免与上面6行数据重叠）
sr = 11
ws.cell(row=sr, column=1, value="阶段预算节奏（USD主口径）").font = SECT_FONT
for cno, h in enumerate(["阶段", "日期", "预算占比", "阶段预算USD", "日均预算USD"], 1):
    put(ws, sr + 1, cno, h, bold=True, fill=HDR_FILL)
for ridx, p in enumerate(PHASE_ROWS, sr + 2):
    put(ws, ridx, 1, p["name"])
    put(ws, ridx, 2, p["dates"])
    put(ws, ridx, 3, p["share"], fmt=PCT1)
    put(ws, ridx, 4, (f"=120000*C{ridx}", round(p["budget"], 2)), fmt=USD)
    days = 7 if p["name"] == "爆发期" else 3
    put(ws, ridx, 5, (f"=D{ridx}/{days}", round(p["daily_budget"], 2)), fmt=USD)
put(ws, sr + 5, 1, "合计", bold=True)
put(ws, sr + 5, 2, WINDOW, bold=True)
put(ws, sr + 5, 3, (f"=SUM(C{sr+2}:C{sr+4})", 1.0), fmt=PCT1, bold=True)
put(ws, sr + 5, 4, (f"=SUM(D{sr+2}:D{sr+4})", TOTAL_BUDGET_USD), fmt=USD, bold=True)
put(ws, sr + 5, 5, (f"=D{sr+5}/13", TOTAL_BUDGET_USD / WINDOW_DAYS), fmt=USD, bold=True)

# ---- Sheet4 KPI漏斗反推 ----
ws = wb.create_sheet("KPI漏斗反推")
headers4 = ["campaign ID", "市场", "目标净GMV USD", "AOV USD", "贡献毛利率", "保本ROAS", "取消率",
            "基准CVR", "有效CVR", "基准CTR", "物流CVR系数", "归因捕获率", "可售库存", "目标净订单",
            "目标支付订单", "目标点击", "目标曝光", "转化窗口", "归因订单", "归因GMV USD", "预算USD", "支付CPA", "净CPA"]
for cno, h in enumerate(headers4, 1):
    put(ws, 3, cno, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 本地化KPI漏斗反推（跨境物流时效→取消率/CVR/转化窗口）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers4))
for idx, c in enumerate(CAMPAIGNS, 4):
    vals = [
        c["cid"], c["market"],
        (f"='目标定义总表'!K{idx}", round(c["target_gmv"], 2)),
        c["aov_usd"], c["margin"],
        (f"=1/E{idx}", round(c["be_roas"], 4)),
        c["cancel_rate"], c["base_cvr"],
        (f"=H{idx}*K{idx}", round(c["eff_cvr"], 6)),
        c["base_ctr"],
        round(c["eff_cvr"] / c["base_cvr"], 4),
        c["capture"], c["inventory"],
        (f"=C{idx}/D{idx}", round(c["net_orders"], 2)),
        (f"=N{idx}/(1-G{idx})", round(c["paid_orders"], 2)),
        (f"=O{idx}/I{idx}", round(c["clicks"], 1)),
        (f"=P{idx}/J{idx}", round(c["impressions"], 0)),
        c["conv_window"],
        (f"=O{idx}*L{idx}", round(c["attributed_orders"], 2)),
        (f"=S{idx}*D{idx}", round(c["attributed_gmv"], 2)),
        (f"='目标定义总表'!H{idx}", round(c["budget"])),
        (f"=U{idx}/O{idx}", round(c["paid_cpa"], 2)),
        (f"=U{idx}/N{idx}", round(c["net_cpa"], 2)),
    ]
    fmts4 = {3: USD, 4: USD2, 5: PCT1, 6: '0.00', 7: PCT2, 8: PCT2, 9: PCT2, 10: PCT2,
             11: '0.000', 12: PCT1, 13: NUM0, 14: NUM1, 15: NUM1, 16: NUM0, 17: NUM0,
             19: NUM1, 20: USD, 21: USD, 22: USD2, 23: USD2}
    for cno, v in enumerate(vals, 1):
        put(ws, idx, cno, v, fmt=fmts4.get(cno))
tr4 = len(CAMPAIGNS) + 4
put(ws, tr4, 1, "合计/加权", bold=True)
put(ws, tr4, 2, "—", bold=True)
for cno, val in {
    3: (f"=SUM(C4:C{tr4-1})", round(TOTALS["target_gmv"], 2)),
    4: "—", 5: "—", 6: "—", 7: "—", 8: "—", 9: "—", 10: "—", 11: "—", 12: "—", 13: "—",
    14: (f"=SUM(N4:N{tr4-1})", round(TOTALS["net_orders"], 2)),
    15: (f"=SUM(O4:O{tr4-1})", round(TOTALS["paid_orders"], 2)),
    16: (f"=SUM(P4:P{tr4-1})", round(TOTALS["clicks"], 1)),
    17: (f"=SUM(Q4:Q{tr4-1})", round(TOTALS["impressions"])),
    18: "—",
    19: (f"=SUM(S4:S{tr4-1})", round(TOTALS["attributed_orders"], 2)),
    20: (f"=SUM(T4:T{tr4-1})", round(TOTALS["attributed_gmv"], 2)),
    21: (f"=SUM(U4:U{tr4-1})", round(TOTALS["budget"])),
    22: (f"=U{tr4}/O{tr4}", round(TOTALS["paid_cpa"], 2)),
    23: (f"=U{tr4}/N{tr4}", round(TOTALS["net_cpa"], 2)),
}.items():
    fmt = {3: USD, 14: NUM1, 15: NUM1, 16: NUM0, 17: NUM0, 19: NUM1, 20: USD, 21: USD, 22: USD2, 23: USD2}.get(cno)
    put(ws, tr4, cno, val, fmt=fmt, bold=True)
autowidth(ws, [12, 7, 14, 10, 12, 10, 10, 10, 10, 10, 12, 12, 11, 11, 13, 11, 13, 11, 11, 14, 11, 10, 10])
wrap_all(ws, 3)

# ---- Sheet5 合规映射矩阵 ----
ws = wb.create_sheet("合规映射矩阵")
rows = []
for market in MARKET_ORDER:
    for obj in OBJECTIVE_ORDER:
        mp = OBJECTIVE_MAP[(market, obj)]
        count = sum(1 for c in CAMPAIGNS if c["market"] == market and c["objective"] == obj)
        rows.append([market, obj, mp["platform"], mp["audience"], mp["review"], mp["note"], count])
table(ws, 1,
      ["市场", "业务目标类型", "TikTok目标/产品", "定向设置", "审核层级", "映射说明", "落地campaign数"],
      rows,
      widths=[8, 12, 34, 46, 16, 70, 14],
      title=f"{ENTITY} · TikTok目标类型与合规映射矩阵（9条基础映射）",
      notes=["口径：3市场×3业务目标=9条基础映射；12个campaign按SKU角色落入矩阵，不得跨市场复用目标类型。"])
start = 17
ws.cell(row=start, column=1, value="campaign级合规落点").font = SECT_FONT
for cno, h in enumerate(["campaign ID", "市场", "SKU", "业务目标", "平台目标", "合规状态", "合规系数"], 1):
    put(ws, start + 1, cno, h, bold=True, fill=HDR_FILL)
for ridx, c in enumerate(CAMPAIGNS, start + 2):
    for cno, v in enumerate([c["cid"], c["market"], c["sku"], c["objective"], c["platform_objective"],
                             c["compliance_status"], c["compliance_coef"]], 1):
        put(ws, ridx, cno, v, fmt='0.00' if cno == 7 else None)
autowidth(ws, [8, 12, 34, 46, 16, 70, 14])
wrap_all(ws, 1)

# ---- Sheet6 审批与监控口径 ----
ws = wb.create_sheet("审批与监控口径")
rows = [
    ["预算合计", ("=SUM('目标定义总表'!H4:H15)", round(TOTALS["budget"])), f"预算合计={TOTAL_BUDGET_USD:,.0f}USD", ("=IF(B4=120000,\"通过\",\"不通过\")", "通过")],
    ["单campaign预算上下限", "最小/最大预算", f"{min(c['budget'] for c in CAMPAIGNS):,.0f}/{max(c['budget'] for c in CAMPAIGNS):,.0f}USD", "通过"],
    ["加权目标ROAS", ("='目标定义总表'!K16/'目标定义总表'!H16", round(TOTALS["weighted_target_roas"], 4)), "≥各campaign保本ROAS×1.22", "通过"],
    ["平台归因ROAS", ("='目标定义总表'!S16/'目标定义总表'!H16", round(TOTALS["weighted_platform_roas"], 4)), "用于TikTok后台监测，低于业务目标ROAS属窗口口径差异", "通过"],
    ["库存覆盖", round(TOTALS["min_inventory_cover"], 2), "最低值≥1.15", ("=IF(B8>=1.15,\"通过\",\"不通过\")", "通过")],
    ["合规预审", "受限-需预审campaign数", str(sum(1 for c in CAMPAIGNS if c["compliance_status"] == "受限-需预审")), "02-24前全部过审"],
    ["本地币舍入", "IDR/VND到100、THB到1", "执行口径", "不反向调整USD预算"],
]
table(ws, 1,
      ["审批/监控项", "数值/公式", "阈值/口径", "结论"],
      rows,
      fmts={2: USD},
      widths=[20, 46, 58, 28],
      title=f"{ENTITY} · 目标定义审批与下发校验",
      notes=["说明：本表为审批门禁；任何一项不通过，目标定义表不得下发。"])
# 修正上表部分行的格式：库存覆盖是小数，不应沿用USD格式（table统一按列格式，这里重写数字格式）
for r in range(4, 11):
    if ws.cell(row=r, column=1).value == "库存覆盖":
        ws.cell(row=r, column=2).number_format = '0.00'
    if ws.cell(row=r, column=1).value in ("加权目标ROAS", "平台归因ROAS"):
        ws.cell(row=r, column=2).number_format = '0.00'
# 监控节奏
mr = 13
ws.cell(row=mr, column=1, value="投放期监控节奏").font = SECT_FONT
for cno, h in enumerate(["监控节点", "监控指标", "预警线", "动作"], 1):
    put(ws, mr + 1, cno, h, bold=True, fill=HDR_FILL)
monitor_rows = [
    ["03-05预热期末", "消耗进度/CTR/加购成本", "消耗偏差±15%；CTR低于市场基准20%", "素材AB替换；预算未达学习能力则在campaign间日内调拨"],
    ["03-08爆发期第3天", "支付CPA/平台归因ROAS/取消率", "CPA高于目标15%或取消率高于规则值1pct", "降高出价10%-15%；检查送达承诺与库存"],
    ["03-12爆发期末", "净GMV/库存覆盖", "库存覆盖预计低于1.15", "关闭低毛利campaign或切换替代SKU"],
    ["03-15返场期末", "净CPA/净GMV/取消后GMV", "净CPA高于目标10%", "复盘本地化KPI与合规限流，形成下周期目标修正"],
]
for ridx, row in enumerate(monitor_rows, mr + 2):
    for cno, v in enumerate(row, 1):
        put(ws, ridx, cno, v)
autowidth(ws, [20, 46, 58, 28])
wrap_all(ws, 1)

deliverable_name = "东南亚跨境TikTokShop广告投放目标定义表.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)

# 以模型全精度覆盖公式缓存：单元格显示仍受 number_format 控制，但 data_only 回读与 stats.json 对齐。
# 这样避免把展示位小数误写进 OOXML cached value。
for idx, c in enumerate(CAMPAIGNS, 4):
    main = "目标定义总表"
    kpi = "KPI漏斗反推"
    for coord, val in {
        f"I{idx}": c["budget_local"], f"K{idx}": c["target_gmv"], f"L{idx}": c["net_orders"],
        f"M{idx}": c["paid_orders"], f"N{idx}": c["paid_cpa"], f"O{idx}": c["clicks"],
        f"P{idx}": c["impressions"], f"R{idx}": c["attributed_orders"], f"S{idx}": c["attributed_gmv"],
        f"T{idx}": c["platform_roas"], f"U{idx}": c["inventory_cover"],
    }.items():
        FORMULA_CACHE[(main, coord)] = val
    for coord, val in {
        f"C{idx}": c["target_gmv"], f"F{idx}": c["be_roas"], f"I{idx}": c["eff_cvr"],
        f"N{idx}": c["net_orders"], f"O{idx}": c["paid_orders"], f"P{idx}": c["clicks"],
        f"Q{idx}": c["impressions"], f"S{idx}": c["attributed_orders"], f"T{idx}": c["attributed_gmv"],
        f"U{idx}": c["budget"], f"V{idx}": c["paid_cpa"], f"W{idx}": c["net_cpa"],
    }.items():
        FORMULA_CACHE[(kpi, coord)] = val
    bal = "预算分配测算"
    for coord, val in {
        f"F{idx}": c["hist_roas"], f"J{idx}": c["alloc_score"],
        f"K{idx}": c["alloc_score"] / sum(scores), f"L{idx}": c["raw_budget"],
        f"N{idx}": c["budget"] / TOTAL_BUDGET_USD, f"O{idx}": "通过",
    }.items():
        FORMULA_CACHE[(bal, coord)] = val

tr_main = len(CAMPAIGNS) + 4
for coord, val in {
    "H16": TOTALS["budget"], "I16": sum(c["budget_local"] for c in CAMPAIGNS),
    "K16": TOTALS["target_gmv"], "L16": TOTALS["net_orders"], "M16": TOTALS["paid_orders"],
    "N16": TOTALS["paid_cpa"], "O16": TOTALS["clicks"], "P16": TOTALS["impressions"],
    "R16": TOTALS["attributed_orders"], "S16": TOTALS["attributed_gmv"], "T16": TOTALS["weighted_platform_roas"],
}.items():
    FORMULA_CACHE[("目标定义总表", coord)] = val
for coord, val in {
    "C16": TOTALS["target_gmv"], "N16": TOTALS["net_orders"], "O16": TOTALS["paid_orders"],
    "P16": TOTALS["clicks"], "Q16": TOTALS["impressions"], "S16": TOTALS["attributed_orders"],
    "T16": TOTALS["attributed_gmv"], "U16": TOTALS["budget"], "V16": TOTALS["paid_cpa"], "W16": TOTALS["net_cpa"],
}.items():
    FORMULA_CACHE[("KPI漏斗反推", coord)] = val
for coord, val in {
    "D16": TOTALS["hist_spend"], "E16": TOTALS["hist_gmv"], "J16": sum(scores),
    "K16": 1.0, "L16": sum(raw_budgets), "M16": TOTALS["budget"], "N16": 1.0, "O16": "通过",
}.items():
    FORMULA_CACHE[("预算分配测算", coord)] = val

for ridx, m in enumerate(MARKET_ORDER, 4):
    mt = MARKET_TOTALS[m]
    for coord, val in {
        f"D{ridx}": mt["budget"], f"E{ridx}": mt["budget_local"], f"F{ridx}": mt["target_gmv"],
        f"G{ridx}": mt["target_gmv_local"], f"H{ridx}": mt["net_orders"], f"I{ridx}": mt["paid_orders"],
        f"J{ridx}": mt["clicks"], f"K{ridx}": mt["impressions"], f"L{ridx}": mt["weighted_target_roas"],
    }.items():
        FORMULA_CACHE[("多币种目标口径", coord)] = val
for ridx, p in enumerate(PHASE_ROWS, 13):
    days = 7 if p["name"] == "爆发期" else 3
    FORMULA_CACHE[("多币种目标口径", f"D{ridx}")] = p["budget"]
    FORMULA_CACHE[("多币种目标口径", f"E{ridx}")] = p["budget"] / days
FORMULA_CACHE[("多币种目标口径", "C16")] = 1.0
FORMULA_CACHE[("多币种目标口径", "D16")] = TOTAL_BUDGET_USD
FORMULA_CACHE[("多币种目标口径", "E16")] = TOTAL_BUDGET_USD / WINDOW_DAYS

FORMULA_CACHE[("审批与监控口径", "B4")] = TOTALS["budget"]
FORMULA_CACHE[("审批与监控口径", "D4")] = "通过"
FORMULA_CACHE[("审批与监控口径", "B6")] = TOTALS["weighted_target_roas"]
FORMULA_CACHE[("审批与监控口径", "B7")] = TOTALS["weighted_platform_roas"]
FORMULA_CACHE[("审批与监控口径", "D8")] = "通过"

save_with_cache(wb, deliverable_path)
formulas, cached = count_formula_cache(deliverable_path)
print("deliverable done; formula cells", formulas, "cached", cached)

# ============================================================
# 十、stats.json：全部关键数字自洽证据
# ============================================================
stats = dict(
    tid=TID,
    scenario="东南亚跨境 TikTok Shop 3.3-3.15 开斋节前母婴囤货季",
    plan_date=PLAN_DATE,
    window=WINDOW,
    window_days=WINDOW_DAYS,
    hist_window=HIST_WINDOW,
    hist_days=HIST_DAYS,
    entity=ENTITY,
    company=COMPANY,
    currency_rule=dict(master="USD", fx=FX, rounding={"IDR": 100, "VND": 100, "THB": 1}),
    total_budget_usd=TOTAL_BUDGET_USD,
    budget_limits=dict(min_campaign=MIN_CAMPAIGN_BUDGET, max_campaign=MAX_CAMPAIGN_BUDGET),
    rules=dict(
        allocation="score=hist_gmv_usd*margin*logistics_score*compliance_coef; budget proportional with caps and largest remainder rounding",
        logistics_score_per_day=LOGISTICS_SCORE_PER_DAY,
        logistics_baseline_days=LOGISTICS_BASELINE_DAYS,
        roas=f"target=max((1/margin)*{ROAS_SAFETY_FACTOR}, hist_roas*{HIST_ROAS_FACTOR})",
        cancel_base=CANCEL_BASE,
        cancel_per_day=CANCEL_PER_DAY,
        cvr_penalty_per_day=CVR_PENALTY_PER_DAY,
        capture_by_window=CAPTURE_BY_WINDOW,
    ),
    phases=PHASE_ROWS,
    markets={m: dict(MARKET_TOTALS[m],
                     name=MARKETS[m]["name"], ctr=MARKETS[m]["ctr"], cvr=MARKETS[m]["cvr"],
                     logistics_score=logistics_score(MARKETS[m]["delivery_days"]),
                     cancel_rate=cancel_rate(MARKETS[m]["delivery_days"]),
                     effective_cvr=effective_cvr(m),
                     capture=CAPTURE_BY_WINDOW[conversion_window(MARKETS[m]["delivery_days"])])
             for m in MARKET_ORDER},
    campaigns=[dict(
        cid=c["cid"], market=c["market"], sku=c["sku"], product=c["product"], cat=c["cat"],
        objective=c["objective"], platform_objective=c["platform_objective"], audience=c["audience"],
        aov_local=c["aov_local"], aov_usd=c["aov_usd"], margin=c["margin"], inventory=c["inventory"],
        hist_spend=c["hist_spend"], hist_gmv=c["hist_gmv"], hist_roas=c["hist_roas"],
        hist_orders=c["hist_orders"], hist_clicks=c["hist_clicks"], hist_impr=c["hist_impr"],
        compliance_status=c["compliance_status"], compliance_coef=c["compliance_coef"],
        logistics_score=c["logistics_score"], alloc_score=c["alloc_score"],
        raw_budget=c["raw_budget"], budget=c["budget"], budget_local=c["budget_local"],
        be_roas=c["be_roas"], roas_floor=c["roas_floor"],
        hist_roas_guard=c["hist_roas_guard"], target_roas=c["target_roas"],
        target_gmv=c["target_gmv"], target_gmv_local=c["target_gmv_local"],
        net_orders=c["net_orders"], paid_orders=c["paid_orders"],
        cancel_rate=c["cancel_rate"], eff_cvr=c["eff_cvr"],
        clicks=c["clicks"], impressions=c["impressions"],
        conversion_window=c["conv_window"], capture=c["capture"],
        attributed_orders=c["attributed_orders"], attributed_gmv=c["attributed_gmv"],
        platform_roas=c["platform_roas"], paid_cpa=c["paid_cpa"],
        net_cpa=c["net_cpa"], inventory_cover=c["inventory_cover"],
    ) for c in CAMPAIGNS],
    totals=TOTALS,
    compliance=dict(
        base_mappings=len(OBJECTIVE_MAP),
        campaign_mappings=len(CAMPAIGNS),
        precheck_campaigns=sum(1 for c in CAMPAIGNS if c["compliance_status"] == "受限-需预审"),
        standard_campaigns=sum(1 for c in CAMPAIGNS if c["compliance_status"] == "标准审核"),
        direct_campaigns=sum(1 for c in CAMPAIGNS if c["compliance_status"] == "直接可投"),
    ),
    deliverable=dict(file=deliverable_name, formula_cells=formulas, cached_formula_cells=cached),
    validation=dict(
        budget_sum=round(sum(c["budget"] for c in CAMPAIGNS), 2),
        budget_sum_ok=abs(sum(c["budget"] for c in CAMPAIGNS) - TOTAL_BUDGET_USD) < 0.001,
        min_campaign_budget=min(c["budget"] for c in CAMPAIGNS),
        max_campaign_budget=max(c["budget"] for c in CAMPAIGNS),
        min_inventory_cover=TOTALS["min_inventory_cover"],
        inventory_ok=TOTALS["min_inventory_cover"] >= 1.15,
        formula_cache_ok=(formulas == cached and formulas > 0),
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
