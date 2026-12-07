#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037425340092196 · 效果广告投放工作流 > 定义广告投放目标（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 年货节全品类大促（CNY 档期）广告投放目标定义。
      人民币口径；天猫/淘宝、京东、抖音电商、拼多多四平台预算总盘；
      由预算总盘与混合ROAS下限反推GMV底线，再按平台×预热/爆发/返场分解；
      ROAS目标由品类加权保本ROAS与历史ROAS双下限确定；KPI漏斗按平台阶段CTR/CVR反推；
      品类GMV、目标件数、库存覆盖与目标类型/合规映射全部落表。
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

TID = "7709037425340092196"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
PLAN_DATE = "2026-01-16"
WINDOW = "2026-01-26~2026-02-15"
WINDOW_DAYS = 21
HIST_WINDOW = "2025-11-16~2026-01-14"
HIST_DAYS = 60
TOTAL_BUDGET = 2580000.0
BLENDED_ROAS_FLOOR = 4.20
GMV_FLOOR = TOTAL_BUDGET * BLENDED_ROAS_FLOOR
MARGIN_COVER_FACTOR = 1.25
MIN_PLATFORM_SHARE = 0.15
MAX_PLATFORM_SHARE = 0.35
MIN_INVENTORY_COVER = 1.10
UNIT = "CNY"

# ============================================================
# 一、输入参数：平台、品类、阶段、历史表现与漏斗基准
# ============================================================
PLATFORMS = {
    "天猫/淘宝": dict(hist_spend=420000.0, hist_gmv=2184000.0, cny_coef=1.05,
                    base_ctr=0.0120, base_cvr=0.0550,
                    product="万相台无界/直通车/品牌旗舰店",
                    role="货架搜索+品牌心智承接",
                    compliance="天猫母婴类目规则：禁绝对化用语；优惠门槛与到手价须同屏明示"),
    "京东": dict(hist_spend=360000.0, hist_gmv=1728000.0, cny_coef=1.00,
                base_ctr=0.0100, base_cvr=0.0480,
                product="京准通/京东快车/购物触点",
                role="货架搜索+自营履约转化",
                compliance="京东开放平台广告规则：价保、自营/POP标识与发货时效不得混用"),
    "抖音电商": dict(hist_spend=520000.0, hist_gmv=1898000.0, cny_coef=1.12,
                   base_ctr=0.0250, base_cvr=0.0260,
                   product="巨量千川/直播/短视频商品卡",
                   role="内容种草+直播转化",
                   compliance="巨量引擎母婴行业规范：达人合作须标识；禁医疗功效与焦虑营销"),
    "拼多多": dict(hist_spend=300000.0, hist_gmv=1230000.0, cny_coef=0.96,
                  base_ctr=0.0180, base_cvr=0.0400,
                  product="多多搜索/多多场景/活动资源位",
                  role="价格转化+下沉市场增量",
                  compliance="拼多多广告规范：补贴、最低价与原价对比须有真实成交依据"),
}
PLATFORM_ORDER = list(PLATFORMS.keys())

CATEGORIES = {
    "NB-DB01": dict(name="纸尿裤拉拉裤年货囤货装", cat="纸尿裤/拉拉裤", price=84.0, margin=0.34,
                    inventory=46500, target_type="复购召回",
                    compliance="不得宣称治疗红屁屁或湿疹；吸收量须标注测试条件"),
    "BF-150": dict(name="防胀气奶瓶年货礼盒", cat="喂养用品", price=65.0, margin=0.40,
                   inventory=28000, target_type="销量转化",
                   compliance="材质、防胀气结构与适用月龄须有检测依据"),
    "BS-4P": dict(name="婴儿床品4件套", cat="家居床品", price=179.0, margin=0.36,
                  inventory=8000, target_type="销量转化",
                  compliance="须明示A类婴幼儿纺织品标识；禁夸大防螨阻燃功效"),
    "BB-1000": dict(name="轻便折叠婴儿车", cat="出行大件", price=1199.0, margin=0.30,
                    inventory=1420, target_type="拉新获客",
                    compliance="须展示3C与适用年龄；不得暗示替代成人看护"),
    "TK-100": dict(name="早教积木年货礼盒", cat="玩具早教", price=119.0, margin=0.38,
                   inventory=13000, target_type="拉新获客",
                   compliance="须标注适用年龄、小零件警示与执行标准"),
    "FM-02": dict(name="辅食料理机年货套装", cat="辅食电器", price=359.0, margin=0.35,
                  inventory=4300, target_type="拉新获客",
                   compliance="食品接触材质须有检测依据；禁宣称治疗或替代医疗建议"),
    "MW-30": dict(name="孕产洗护礼盒", cat="孕产洗护", price=149.0, margin=0.43,
                  inventory=7200, target_type="复购召回",
                  compliance="禁药妆、医疗功效与孕期绝对安全宣称"),
}
CATEGORY_ORDER = list(CATEGORIES.keys())

# 平台GMV结构。该结构是GMV占比，不是订单量占比；平台AOV必须用调和均值反推。
CATEGORY_MIX = {
    "天猫/淘宝": {"NB-DB01": 0.28, "BF-150": 0.14, "BS-4P": 0.12, "BB-1000": 0.16,
                "TK-100": 0.10, "FM-02": 0.12, "MW-30": 0.08},
    "京东": {"NB-DB01": 0.32, "BF-150": 0.12, "BS-4P": 0.10, "BB-1000": 0.18,
             "TK-100": 0.08, "FM-02": 0.12, "MW-30": 0.08},
    "抖音电商": {"NB-DB01": 0.24, "BF-150": 0.16, "BS-4P": 0.10, "BB-1000": 0.10,
               "TK-100": 0.16, "FM-02": 0.14, "MW-30": 0.10},
    "拼多多": {"NB-DB01": 0.38, "BF-150": 0.16, "BS-4P": 0.10, "BB-1000": 0.06,
              "TK-100": 0.12, "FM-02": 0.10, "MW-30": 0.08},
}

PHASES = [
    dict(name="预热期", dates="2026-01-26~2026-02-01", days=7, weight=0.25,
         ctr_mult=1.05, cvr_mult=0.90, roas_factor=0.95,
         goal="种草蓄水、加购收藏与人群资产累积"),
    dict(name="爆发期", dates="2026-02-02~2026-02-08", days=7, weight=0.55,
         ctr_mult=1.00, cvr_mult=1.00, roas_factor=0.92,
         goal="成交冲刺、直播转化与年货礼盒放量"),
    dict(name="返场期", dates="2026-02-09~2026-02-15", days=7, weight=0.20,
         ctr_mult=0.92, cvr_mult=1.12, roas_factor=1.05,
         goal="返场召回、尾货清仓与复购承接"),
]
PHASE_ORDER = [p["name"] for p in PHASES]
PHASE_BY_NAME = {p["name"]: p for p in PHASES}

for p in PLATFORM_ORDER:
    assert abs(sum(CATEGORY_MIX[p].values()) - 1.0) < 1e-9

# ============================================================
# 二、模型计算（自下而上，可复算）
# ============================================================
def round_half_up(x: float, ndigits: int = 0) -> float:
    mul = 10 ** ndigits
    return math.floor(x * mul + 0.5) / mul


def allocate_integer(total: float, raw_values: list[float], labels: list[str], priority=None) -> list[int]:
    """最大余数法取整；并列时按priority中靠前标签优先。"""
    floors = [int(math.floor(v)) for v in raw_values]
    residual = int(round(total)) - sum(floors)
    pri = {lab: i for i, lab in enumerate(priority or labels)}
    order = sorted(range(len(raw_values)), key=lambda i: (-(raw_values[i] - floors[i]), pri.get(labels[i], 999), labels[i]))
    for i in order[:residual]:
        floors[i] += 1
    assert sum(floors) == int(round(total))
    return floors


def fmt_money(x: float) -> str:
    return f"{x:,.0f}"


def fmt_pct(x: float, digits: int = 1) -> str:
    return f"{x * 100:.{digits}f}%"


# 平台加权参数
for p in PLATFORM_ORDER:
    mix = CATEGORY_MIX[p]
    weighted_margin = sum(mix[c] * CATEGORIES[c]["margin"] for c in CATEGORY_ORDER)
    harmonic_aov = 1.0 / sum(mix[c] / CATEGORIES[c]["price"] for c in CATEGORY_ORDER)
    type_mix = defaultdict(float)
    for c, share in mix.items():
        type_mix[CATEGORIES[c]["target_type"]] += share
    main_type = max(type_mix, key=lambda k: (type_mix[k], k))
    PLATFORMS[p].update(
        hist_roas=PLATFORMS[p]["hist_gmv"] / PLATFORMS[p]["hist_spend"],
        weighted_margin=weighted_margin,
        be_roas=1.0 / weighted_margin,
        roas_floor=(1.0 / weighted_margin) * MARGIN_COVER_FACTOR,
        aov=harmonic_aov,
        type_mix=dict(type_mix),
        main_type=main_type,
        weighted_hist_gmv=PLATFORMS[p]["hist_gmv"] * PLATFORMS[p]["cny_coef"],
    )

# R-03：平台预算分配
weighted_sum = sum(PLATFORMS[p]["weighted_hist_gmv"] for p in PLATFORM_ORDER)
raw_budgets = [TOTAL_BUDGET * PLATFORMS[p]["weighted_hist_gmv"] / weighted_sum for p in PLATFORM_ORDER]
final_budgets = allocate_integer(TOTAL_BUDGET, raw_budgets, PLATFORM_ORDER)
for p, raw_b, final_b in zip(PLATFORM_ORDER, raw_budgets, final_budgets):
    PLATFORMS[p].update(raw_budget=raw_b, budget=float(final_b), budget_share=final_b / TOTAL_BUDGET)
    assert MIN_PLATFORM_SHARE <= final_b / TOTAL_BUDGET <= MAX_PLATFORM_SHARE
assert sum(PLATFORMS[p]["budget"] for p in PLATFORM_ORDER) == TOTAL_BUDGET

# R-04：平台内阶段拆分
stage_budgets: dict[tuple[str, str], float] = {}
stage_raw_budgets: dict[tuple[str, str], float] = {}
for p in PLATFORM_ORDER:
    raws = [PLATFORMS[p]["budget"] * ph["weight"] for ph in PHASES]
    vals = allocate_integer(PLATFORMS[p]["budget"], raws, PHASE_ORDER, priority=["爆发期", "预热期", "返场期"])
    for ph, raw_v, final_v in zip(PHASES, raws, vals):
        stage_raw_budgets[(p, ph["name"])] = raw_v
        stage_budgets[(p, ph["name"])] = float(final_v)
        assert abs(sum(vals) - PLATFORMS[p]["budget"]) < 0.01

# R-05~R-07：逐平台×阶段目标计算
UNITS: list[dict] = []
for p in PLATFORM_ORDER:
    pd = PLATFORMS[p]
    for ph in PHASES:
        s = ph["name"]
        budget = stage_budgets[(p, s)]
        hist_guard = pd["hist_roas"] * ph["roas_factor"]
        roas_unrounded = max(pd["roas_floor"], hist_guard)
        target_roas = round_half_up(roas_unrounded, 2)
        target_gmv = budget * target_roas
        orders = target_gmv / pd["aov"]
        cpa = budget / orders
        ctr = round_half_up(pd["base_ctr"] * ph["ctr_mult"], 6)
        cvr = round_half_up(pd["base_cvr"] * ph["cvr_mult"], 6)
        clicks = orders / cvr
        impressions = clicks / ctr
        top_cats = sorted(CATEGORY_MIX[p].items(), key=lambda kv: -kv[1])[:3]
        unit = dict(
            id=f"{PLATFORM_ORDER.index(p) + 1:02d}-{PHASE_ORDER.index(s) + 1}",
            platform=p, stage=s, dates=ph["dates"], days=ph["days"],
            budget=budget, budget_share=budget / TOTAL_BUDGET,
            hist_roas=pd["hist_roas"], roas_factor=ph["roas_factor"], hist_guard=hist_guard,
            be_roas=pd["be_roas"], roas_floor=pd["roas_floor"], roas_unrounded=roas_unrounded,
            target_roas=target_roas, aov=pd["aov"], target_gmv=target_gmv,
            orders=orders, cpa=cpa, ctr=ctr, cvr=cvr, clicks=clicks, impressions=impressions,
            main_type=pd["main_type"],
            top_cats=" / ".join(f"{CATEGORIES[c]['cat']}{fmt_pct(sh, 0)}" for c, sh in top_cats),
            strategy=f"{ph['goal']}；{pd['role']}",
            compliance=pd["compliance"],
        )
        UNITS.append(unit)

# 汇总
TOTALS = dict(
    budget=sum(u["budget"] for u in UNITS),
    target_gmv=sum(u["target_gmv"] for u in UNITS),
    orders=sum(u["orders"] for u in UNITS),
    clicks=sum(u["clicks"] for u in UNITS),
    impressions=sum(u["impressions"] for u in UNITS),
)
TOTALS["weighted_target_roas"] = TOTALS["target_gmv"] / TOTALS["budget"]
TOTALS["cpa"] = TOTALS["budget"] / TOTALS["orders"]
TOTALS["gmv_floor"] = GMV_FLOOR
TOTALS["gmv_gap"] = TOTALS["target_gmv"] - GMV_FLOOR
TOTALS["gmv_floor_coverage"] = TOTALS["target_gmv"] / GMV_FLOOR

PLATFORM_TOTALS: dict[str, dict] = {}
for p in PLATFORM_ORDER:
    rows = [u for u in UNITS if u["platform"] == p]
    b = sum(u["budget"] for u in rows)
    g = sum(u["target_gmv"] for u in rows)
    o = sum(u["orders"] for u in rows)
    cl = sum(u["clicks"] for u in rows)
    im = sum(u["impressions"] for u in rows)
    PLATFORM_TOTALS[p] = dict(budget=b, target_gmv=g, orders=o, clicks=cl, impressions=im,
                              roas=g / b, cpa=b / o, share=b / TOTAL_BUDGET)

STAGE_TOTALS: dict[str, dict] = {}
for s in PHASE_ORDER:
    rows = [u for u in UNITS if u["stage"] == s]
    b = sum(u["budget"] for u in rows)
    g = sum(u["target_gmv"] for u in rows)
    o = sum(u["orders"] for u in rows)
    cl = sum(u["clicks"] for u in rows)
    im = sum(u["impressions"] for u in rows)
    STAGE_TOTALS[s] = dict(budget=b, target_gmv=g, orders=o, clicks=cl, impressions=im,
                           roas=g / b, cpa=b / o, share=b / TOTAL_BUDGET,
                           daily_budget=b / PHASE_BY_NAME[s]["days"])

CATEGORY_TARGETS: dict[str, dict] = {}
for c in CATEGORY_ORDER:
    cd = CATEGORIES[c]
    by_platform = {p: PLATFORM_TOTALS[p]["target_gmv"] * CATEGORY_MIX[p][c] for p in PLATFORM_ORDER}
    gmv = sum(by_platform.values())
    units = gmv / cd["price"]
    cover = cd["inventory"] / units
    CATEGORY_TARGETS[c] = dict(target_gmv=gmv, target_units=units, inventory=cd["inventory"],
                               cover=cover, by_platform=by_platform,
                               check="通过" if cover >= MIN_INVENTORY_COVER else "补货/降目标")
    assert cover >= MIN_INVENTORY_COVER

OBJECTIVE_TOTALS: dict[str, dict] = {}
for typ in ["拉新获客", "复购召回", "销量转化"]:
    cats = [c for c in CATEGORY_ORDER if CATEGORIES[c]["target_type"] == typ]
    gmv = sum(CATEGORY_TARGETS[c]["target_gmv"] for c in cats)
    units = sum(CATEGORY_TARGETS[c]["target_units"] for c in cats)
    OBJECTIVE_TOTALS[typ] = dict(categories=cats, target_gmv=gmv, target_units=units,
                                 gmv_share=gmv / TOTALS["target_gmv"],
                                 min_cover=min(CATEGORY_TARGETS[c]["cover"] for c in cats))

category_order_recon_diff = abs(sum(CATEGORY_TARGETS[c]["target_units"] for c in CATEGORY_ORDER) - TOTALS["orders"])
assert category_order_recon_diff < 0.01
assert TOTALS["weighted_target_roas"] >= BLENDED_ROAS_FLOOR
assert TOTALS["target_gmv"] >= GMV_FLOOR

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
RMB = '#,##0'
RMB2 = '#,##0.00'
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


print("=== 年货节目标定义模型 ===")
print("platform budgets", {p: PLATFORMS[p]["budget"] for p in PLATFORM_ORDER})
print("totals", {k: round(v, 2) if isinstance(v, float) else v for k, v in TOTALS.items()})
print("stage totals", {s: {k: round(v, 2) if isinstance(v, float) else v for k, v in STAGE_TOTALS[s].items() if k in ("budget", "target_gmv", "orders", "roas")} for s in PHASE_ORDER})
print("min inventory cover", round(min(CATEGORY_TARGETS[c]["cover"] for c in CATEGORY_ORDER), 4))

# ============================================================
# 四、附件01 年货节任务书与预算总盘
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务书"
table(ws, 1,
      ["项目", "内容"],
      [
       ["任务名称", "2026年货节全品类效果广告投放目标定义"],
       ["计划基准日", PLAN_DATE],
       ["投放窗口", f"{WINDOW}，共{WINDOW_DAYS}天"],
       ["历史参照窗口", f"{HIST_WINDOW}，共{HIST_DAYS}天"],
       ["广告预算总盘", f"{fmt_money(TOTAL_BUDGET)} 元（人民币，21天合计，不得超支）"],
       ["混合ROAS下限", f"{BLENDED_ROAS_FLOOR:.2f}（财务与增长委员会联合审批口径）"],
       ["GMV底线反推", f"预算总盘×混合ROAS下限={fmt_money(GMV_FLOOR)} 元；自下而上目标GMV不得低于该底线"],
       ["投放平台", "天猫/淘宝、京东、抖音电商、拼多多"],
       ["品类范围", "纸尿裤/拉拉裤、喂养用品、家居床品、出行大件、玩具早教、辅食电器、孕产洗护七个年货节在售品类"],
       ["核心交付", "《年货节全品类广告投放目标定义表》：平台×阶段预算、ROAS/CPA、GMV/订单/点击/曝光、品类库存覆盖、目标类型与合规映射"],
       ["审批要求", "增长负责人+财务负责人+平台合规负责人三方联签后下发；预算、ROAS与GMV口径不得会后手改"],
      ],
      widths=[20, 112],
      title=f"{ENTITY} · 附件01 年货节全品类投放任务书与预算总盘（{PLAN_DATE}发布）",
      notes=["口径：全部金额为人民币元；本任务不使用美元或跨币种折算；预算总盘为效果广告费用，不含平台资源位置换与达人佣金。"])
ws2 = wb.create_sheet("阶段与约束")
phase_rows = [[ph["name"], ph["dates"], ph["days"], ph["weight"], ph["goal"],
               f"CTR系数{ph['ctr_mult']:.2f}/CVR系数{ph['cvr_mult']:.2f}/ROAS系数{ph['roas_factor']:.2f}"]
              for ph in PHASES]
phase_rows.append(["合计", WINDOW, WINDOW_DAYS, 1.0, "三阶段合计", "—"])
table(ws2, 1,
      ["阶段", "日期", "天数", "预算权重", "阶段目标", "漏斗/ROAS系数"],
      phase_rows,
      fmts={4: PCT1},
      widths=[12, 28, 10, 12, 52, 44],
      title=f"{ENTITY} · 附件01 年货节阶段节奏（预热/爆发/返场）",
      notes=["阶段权重为平台内预算拆分权重；平台间预算由R-03决定；尾差按最大余数法处理，并列时优先爆发期、其次预热期。"],
      bold_last=True)
ws3 = wb.create_sheet("约束与审批")
table(ws3, 1,
      ["约束编号", "约束项", "阈值/条件", "说明"],
      [
       ["C-01", "总预算约束", f"Σ平台预算={fmt_money(TOTAL_BUDGET)}元", "预算总盘不得超支，也不得以未使用名义少分"],
       ["C-02", "平台预算占比", f"单平台{fmt_pct(MIN_PLATFORM_SHARE, 0)}~{fmt_pct(MAX_PLATFORM_SHARE, 0)}", "防止单平台过度集中或长尾平台失去测试意义"],
       ["C-03", "混合ROAS下限", f"Σ目标GMV/Σ预算≥{BLENDED_ROAS_FLOOR:.2f}", "自下而上目标未达底线时必须重分配或下调GMV承诺"],
       ["C-04", "GMV底线", f"Σ目标GMV≥{fmt_money(GMV_FLOOR)}元", "预算总盘×混合ROAS下限"],
       ["C-05", "库存覆盖", f"品类可售库存/目标件数≥{MIN_INVENTORY_COVER:.2f}", "库存含春节前可入仓在途，覆盖不足须补货或下调目标"],
       ["C-06", "合规前置", "素材与落地页通过平台预审", "母婴类目禁绝对化、医疗功效、虚假原价与焦虑营销"],
       ["C-07", "审批", "增长+财务+合规三方联签", "目标定义表审批后作为投放执行唯一考核底稿"],
      ],
      widths=[12, 22, 36, 72],
      title=f"{ENTITY} · 附件01 预算与目标约束",
      notes=["说明：C-03/C-04是反推校验线；C-05是年货节物流截止前的供给约束；任何一项不通过均不得下发投放。"])
wb.save(os.path.join(ATT, "附件01_年货节任务书与预算总盘.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 平台历史表现与预算权重
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "平台历史表现"
hist_rows = []
for p in PLATFORM_ORDER:
    d = PLATFORMS[p]
    hist_rows.append([p, d["product"], d["role"], d["hist_spend"], d["hist_gmv"], d["hist_roas"],
                      d["hist_spend"] / HIST_DAYS, d["hist_gmv"] / HIST_DAYS])
hist_rows.append(["合计", "—", "—", sum(PLATFORMS[p]["hist_spend"] for p in PLATFORM_ORDER),
                  sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER),
                  sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER) / sum(PLATFORMS[p]["hist_spend"] for p in PLATFORM_ORDER),
                  sum(PLATFORMS[p]["hist_spend"] for p in PLATFORM_ORDER) / HIST_DAYS,
                  sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER) / HIST_DAYS])
table(ws, 1,
      ["平台", "广告产品", "平台角色", "历史花费(元)", "历史归因GMV(元)", "历史ROAS", "日均花费(元)", "日均归因GMV(元)"],
      hist_rows,
      fmts={4: RMB, 5: RMB, 6: NUM2, 7: RMB, 8: RMB},
      widths=[14, 30, 30, 16, 18, 12, 14, 18],
      title=f"{ENTITY} · 附件02 平台历史投放表现（{HIST_WINDOW}，{HIST_DAYS}天）",
      notes=["口径：平台归因GMV为对应历史窗口内广告触达后7天内支付GMV；退款与取消已在平台归因口径内净额化。"],
      bold_last=True)
ws2 = wb.create_sheet("预算权重")
weight_rows = []
for p in PLATFORM_ORDER:
    d = PLATFORMS[p]
    weight_rows.append([p, d["hist_gmv"], d["cny_coef"], d["weighted_hist_gmv"],
                        d["weighted_hist_gmv"] / weighted_sum, d["raw_budget"], d["budget"], d["budget_share"],
                        "通过" if MIN_PLATFORM_SHARE <= d["budget_share"] <= MAX_PLATFORM_SHARE else "复核"])
weight_rows.append(["合计", sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER), "—", weighted_sum, 1.0,
                    sum(raw_budgets), TOTAL_BUDGET, 1.0, "通过"])
table(ws2, 1,
      ["平台", "历史归因GMV(元)", "CNY机会系数", "加权历史GMV(元)", "加权占比", "理论预算(元)", "取整预算(元)", "实际占比", "占比校验"],
      weight_rows,
      fmts={2: RMB, 4: RMB, 5: PCT2, 6: RMB2, 7: RMB, 8: PCT2},
      widths=[14, 18, 14, 18, 12, 16, 16, 12, 12],
      title=f"{ENTITY} · 附件02 年货节平台预算权重测算输入",
      notes=["R-03：平台预算=总预算×加权历史GMV/Σ加权历史GMV；加权历史GMV=历史归因GMV×CNY机会系数；取整采用最大余数法。"],
      bold_last=True)
ws3 = wb.create_sheet("系数依据")
table(ws3, 1,
      ["平台", "CNY机会系数", "依据", "不采用更高/更低系数的原因"],
      [
       ["天猫/淘宝", 1.05, "年货节品牌搜索与店铺会员承接稳定，礼盒装转化强", "货架流量竞争加剧，CPC上浮抵消部分增量"],
       ["京东", 1.00, "自营履约与价保心智稳定，作为基准平台", "春节前履约确定性高但平台补贴弹性有限"],
       ["抖音电商", 1.12, "年货礼盒短视频/直播内容放量，节前种草效率高", "转化波动与退货风险高，不进一步上调"],
       ["拼多多", 0.96, "价格敏感人群有增量，但低价竞争压缩有效GMV质量", "低价冲量会稀释毛利，不作主增量平台"],
      ],
      widths=[14, 14, 64, 64],
      title=f"{ENTITY} · 附件02 CNY机会系数依据",
      notes=["系数只影响预算分配权重，不直接改变平台ROAS目标；ROAS目标仍按R-05由保本与历史双下限确定。"])
wb.save(os.path.join(ATT, "附件02_平台历史表现与预算权重.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 品类价格毛利与库存
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类参数"
cat_rows = []
for c in CATEGORY_ORDER:
    d = CATEGORIES[c]
    cat_rows.append([c, d["name"], d["cat"], d["price"], d["margin"], 1 / d["margin"],
                     d["inventory"], d["target_type"], d["compliance"]])
table(ws, 1,
      ["品类编码", "商品/组合", "类目", "年货节到手价(元)", "大促毛利率", "保本ROAS", "可售库存(件)", "目标类型", "合规要点"],
      cat_rows,
      fmts={4: RMB2, 5: PCT1, 6: NUM2, 7: NUM0},
      widths=[12, 28, 16, 18, 12, 12, 14, 12, 62],
      title=f"{ENTITY} · 附件03 年货节品类价格、毛利与库存（春节前可售口径）",
      notes=["口径：到手价为含平台券/店铺券后的成交口径；大促毛利率已扣除年货节折扣、平台扣点、物流与包材，不含广告费；保本ROAS=1/大促毛利率。"])
ws2 = wb.create_sheet("平台品类结构")
mix_rows = []
for p in PLATFORM_ORDER:
    d = PLATFORMS[p]
    row = [p] + [CATEGORY_MIX[p][c] for c in CATEGORY_ORDER] + [d["weighted_margin"], d["be_roas"], d["roas_floor"], d["aov"], d["main_type"]]
    mix_rows.append(row)
table(ws2, 1,
      ["平台"] + [CATEGORIES[c]["cat"] for c in CATEGORY_ORDER] + ["加权大促毛利率", "平台保本ROAS", "ROAS下限", "品类调和AOV(元)", "主目标类型"],
      mix_rows,
      fmts={**{i: PCT1 for i in range(2, 9)}, 9: PCT1, 10: NUM2, 11: NUM2, 12: RMB2},
      widths=[14, 14, 12, 12, 12, 12, 12, 12, 16, 14, 12, 16, 14],
      title=f"{ENTITY} · 附件03 平台GMV品类结构与加权参数",
      notes=["关键口径：品类结构为GMV占比。平台AOV=1/Σ(品类GMV占比/品类到手价)，即调和均值；不得用算术加权价，否则平台订单量无法与品类件数勾稽。"])
ws3 = wb.create_sheet("库存口径")
table(ws3, 1,
      ["项目", "口径"],
      [
       ["可售库存", "2026-01-16华东/华南/华北三仓现货+02-05前可入仓在途-安全库存"],
       ["库存覆盖倍数", "可售库存件数/目标件数；R-08要求≥1.10"],
       ["目标件数", "品类目标GMV/年货节到手价；品类目标GMV由平台目标GMV×平台品类GMV占比加总"],
       ["物流约束", "2026-02-10后只承诺同城/省内时效，春节停运风险不纳入追加库存"],
      ],
      widths=[18, 110],
      title=f"{ENTITY} · 附件03 库存口径说明")
wb.save(os.path.join(ATT, "附件03_品类价格毛利与库存.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 平台阶段漏斗基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "平台基准"
bench_rows = []
for p in PLATFORM_ORDER:
    d = PLATFORMS[p]
    bench_rows.append([p, d["product"], d["base_ctr"], d["base_cvr"], d["role"],
                       f"{HIST_WINDOW}平台分计划有效CTR/CVR中位数"])
table(ws, 1,
      ["平台", "广告产品", "基础CTR", "基础CVR", "平台角色", "基准来源"],
      bench_rows,
      fmts={3: PCT2, 4: PCT2},
      widths=[14, 34, 12, 12, 34, 56],
      title=f"{ENTITY} · 附件04 平台基础漏斗基准（{HIST_DAYS}天历史窗口）",
      notes=["CTR=点击/曝光；CVR=支付订单/点击。阶段有效漏斗=基础值×阶段系数，阶段系数见「阶段有效漏斗」。"])
ws2 = wb.create_sheet("阶段有效漏斗")
eff_rows = []
for u in UNITS:
    ph = PHASE_BY_NAME[u["stage"]]
    eff_rows.append([u["platform"], u["stage"], u["dates"], ph["ctr_mult"], ph["cvr_mult"],
                     u["ctr"], u["cvr"], ph["goal"]])
table(ws2, 1,
      ["平台", "阶段", "日期", "CTR系数", "CVR系数", "有效CTR", "有效CVR", "阶段解释"],
      eff_rows,
      fmts={4: NUM2, 5: NUM2, 6: PCT2, 7: PCT2},
      widths=[14, 10, 28, 10, 10, 12, 12, 56],
      title=f"{ENTITY} · 附件04 平台×阶段有效CTR/CVR基准",
      notes=["预热期CTR高但CVR低，适合蓄水；爆发期回到基准；返场期CTR下降但再营销/召回提高CVR。KPI反推必须使用本表有效值。"])
ws3 = wb.create_sheet("口径说明")
table(ws3, 1,
      ["说明项", "内容"],
      [
       ["漏斗公式", "目标点击=目标订单/有效CVR；目标曝光=目标点击/有效CTR"],
       ["平台差异", "抖音电商高CTR低CVR，货架平台低CTR高CVR；不得跨平台套用同一漏斗"],
       ["阶段差异", "预热期CVR×0.90，返场期CVR×1.12；CTR分别×1.05与×0.92"],
       ["用途边界", "本基准只用于目标定义反推，不用于投放后归因验收；验收以平台实际报表为准"],
      ],
      widths=[18, 110],
      title=f"{ENTITY} · 附件04 漏斗口径说明")
wb.save(os.path.join(ATT, "附件04_平台阶段漏斗基准.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 目标定义规则与合规映射
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标定义规则"
table(ws, 1,
      ["规则编号", "规则项", "定义/公式", "说明"],
      [
       ["R-01", "预算总盘", f"广告预算总盘={fmt_money(TOTAL_BUDGET)}元，Σ平台预算必须等于总盘", "年货节21天效果广告费用，不含达人佣金与资源置换"],
       ["R-02", "GMV/ROAS反推", f"GMV底线=预算总盘×混合ROAS下限={fmt_money(TOTAL_BUDGET)}×{BLENDED_ROAS_FLOOR:.2f}={fmt_money(GMV_FLOOR)}元；自下而上Σ目标GMV不得低于底线", "混合ROAS=Σ目标GMV/Σ预算"],
       ["R-03", "平台预算分配", "加权历史GMV=历史归因GMV×CNY机会系数；平台预算=总预算×平台加权历史GMV/Σ加权历史GMV，最大余数法取整", "单平台占比须满足15%~35%"],
       ["R-04", "阶段预算拆分", "每平台按预热25%/爆发55%/返场20%拆分，最大余数法取整；并列优先爆发期、其次预热期", "阶段预算合计必须等于该平台预算"],
       ["R-05", "ROAS目标", "目标ROAS=max(平台保本ROAS×1.25, 历史ROAS×阶段ROAS系数)，保留2位小数；平台保本ROAS=1/平台品类加权大促毛利率", "阶段系数：预热0.95/爆发0.92/返场1.05"],
       ["R-06", "GMV/订单/CPA", "目标GMV=预算×目标ROAS；目标订单=目标GMV/平台品类调和AOV；目标CPA=预算/目标订单", "调和AOV=1/Σ(品类GMV占比/品类到手价)"],
       ["R-07", "点击/曝光反推", "目标点击=目标订单/有效CVR；目标曝光=目标点击/有效CTR", "有效CTR/CVR按附件04平台×阶段表"],
       ["R-08", "品类库存校验", "品类目标GMV=Σ平台目标GMV×平台品类GMV占比；目标件数=品类目标GMV/到手价；库存覆盖=可售库存/目标件数≥1.10", "覆盖不足须补货或下调对应品类目标"],
       ["R-09", "目标类型与合规映射", "按类目映射拉新获客/复购召回/销量转化，并按平台合规规则输出素材与落地页限制", "目标类型用于策略与素材方向，不改变预算公式"],
       ["R-10", "口径复核与审批", "复核Σ预算、ΣGMV、混合ROAS、库存覆盖与公式勾稽；增长+财务+合规三方联签", "审批后作为投放执行唯一考核底稿"],
      ],
      widths=[10, 18, 86, 58],
      title=f"{ENTITY} · 附件05 年货节广告投放目标定义规则 R-01~R-10（2026-01版）",
      notes=["本规则只适用于2026年货节全品类目标定义；历史窗口、目标窗口、币种和阶段权重不得混用其他档期。"])
ws2 = wb.create_sheet("目标类型映射")
type_rows = []
for typ in ["拉新获客", "复购召回", "销量转化"]:
    cats = [c for c in CATEGORY_ORDER if CATEGORIES[c]["target_type"] == typ]
    type_rows.append([typ, "、".join(f"{CATEGORIES[c]['cat']}" for c in cats),
                      {"拉新获客": "高客单/礼盒新客首单，素材强调年货场景、品质背书与新客权益",
                       "复购召回": "高频消耗与孕产复购，素材强调囤货周期、会员权益与老客券",
                       "销量转化": "中低客单标品冲量，素材强调到手价、礼盒组合与限时权益"}[typ],
                      "禁绝对化用语；母婴类目不得医疗功效宣称；价格与优惠门槛须真实"])
table(ws2, 1,
      ["目标类型", "适用类目", "策略要点", "通用合规要求"], type_rows,
      widths=[14, 42, 70, 56],
      title=f"{ENTITY} · 附件05 目标类型与类目映射")
ws3 = wb.create_sheet("平台合规映射")
comp_rows = []
for p in PLATFORM_ORDER:
    comp_rows.append([p, PLATFORMS[p]["product"], PLATFORMS[p]["compliance"],
                      "投放前完成素材预审；落地页价格、库存与发货时效同步复核"])
table(ws3, 1,
      ["平台", "广告产品", "平台合规映射", "前置动作"], comp_rows,
      widths=[14, 34, 86, 50],
      title=f"{ENTITY} · 附件05 平台合规映射")
wb.save(os.path.join(ATT, "附件05_目标定义规则与合规映射.xlsx"))
print("att05 done")

# ============================================================
# 九、deliverable《年货节全品类广告投放目标定义表.xlsx》7 sheets
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 目标定义总表 ----
ws = wb.active
ws.title = "目标定义总表"
headers = ["平台", "阶段", "投放单元ID", "预算(元)", "预算占比", "品类调和AOV(元)", "目标ROAS",
           "目标GMV(元)", "目标订单", "目标CPA(元)", "有效CTR", "有效CVR", "目标点击", "目标曝光",
           "主目标类型", "重点品类结构", "策略要点", "合规映射"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 年货节全品类广告投放目标定义总表（{WINDOW}，预算{fmt_money(TOTAL_BUDGET)}元）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for idx, u in enumerate(UNITS, 4):
    vals = [u["platform"], u["stage"], u["id"], u["budget"],
            (f"=D{idx}/$D$16", u["budget_share"]), u["aov"], u["target_roas"],
            (f"=D{idx}*G{idx}", u["target_gmv"]),
            (f"=H{idx}/F{idx}", u["orders"]),
            (f"=D{idx}/I{idx}", u["cpa"]),
            u["ctr"], u["cvr"],
            (f"=I{idx}/L{idx}", u["clicks"]),
            (f"=M{idx}/K{idx}", u["impressions"]),
            u["main_type"], u["top_cats"], u["strategy"], u["compliance"]]
    fmts = {4: RMB, 5: PCT2, 6: RMB2, 7: NUM2, 8: RMB, 9: NUM1, 10: RMB2,
            11: PCT2, 12: PCT2, 13: NUM1, 14: NUM0}
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=fmts.get(c))
# 合计行16
tr = 16
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, "—", bold=True)
put(ws, tr, 3, "12单元", bold=True)
put(ws, tr, 4, ("=SUM(D4:D15)", TOTALS["budget"]), fmt=RMB, bold=True)
put(ws, tr, 5, ("=SUM(E4:E15)", 1.0), fmt=PCT2, bold=True)
put(ws, tr, 6, "—", bold=True)
put(ws, tr, 7, ("=H16/D16", TOTALS["weighted_target_roas"]), fmt=NUM2, bold=True)
put(ws, tr, 8, ("=SUM(H4:H15)", TOTALS["target_gmv"]), fmt=RMB, bold=True)
put(ws, tr, 9, ("=SUM(I4:I15)", TOTALS["orders"]), fmt=NUM1, bold=True)
put(ws, tr, 10, ("=D16/I16", TOTALS["cpa"]), fmt=RMB2, bold=True)
put(ws, tr, 11, "—", bold=True)
put(ws, tr, 12, "—", bold=True)
put(ws, tr, 13, ("=SUM(M4:M15)", TOTALS["clicks"]), fmt=NUM1, bold=True)
put(ws, tr, 14, ("=SUM(N4:N15)", TOTALS["impressions"]), fmt=NUM0, bold=True)
for c in range(15, 19):
    put(ws, tr, c, "—", bold=True)
autowidth(ws, [12, 10, 12, 13, 11, 16, 11, 15, 12, 12, 10, 10, 13, 15, 12, 42, 62, 76])
wrap_all(ws, 3)

# ---- Sheet2 预算分配测算 ----
ws = wb.create_sheet("预算分配测算")
headers2 = ["平台", "历史花费(元)", "历史归因GMV(元)", "历史ROAS", "CNY机会系数", "加权历史GMV(元)",
            "加权占比", "理论预算(元)", "取整预算(元)", "实际占比", "占比校验"]
for c, h in enumerate(headers2, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 平台预算分配测算（R-03，总预算{fmt_money(TOTAL_BUDGET)}元）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers2))
for idx, p in enumerate(PLATFORM_ORDER, 4):
    d = PLATFORMS[p]
    vals = [p, d["hist_spend"], d["hist_gmv"],
            (f"=C{idx}/B{idx}", d["hist_roas"]), d["cny_coef"],
            (f"=C{idx}*E{idx}", d["weighted_hist_gmv"]),
            (f"=F{idx}/$F$8", d["weighted_hist_gmv"] / weighted_sum),
            (f"=G{idx}*$I$8", d["raw_budget"]),
            d["budget"],
            (f"=I{idx}/$I$8", d["budget_share"]),
            (f"=IF(AND(J{idx}>={MIN_PLATFORM_SHARE},J{idx}<={MAX_PLATFORM_SHARE}),\"通过\",\"复核\")", "通过")]
    fmts = {2: RMB, 3: RMB, 4: NUM2, 6: RMB, 7: PCT2, 8: RMB2, 9: RMB, 10: PCT2}
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=fmts.get(c))
tr = 8
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, ("=SUM(B4:B7)", sum(PLATFORMS[p]["hist_spend"] for p in PLATFORM_ORDER)), fmt=RMB, bold=True)
put(ws, tr, 3, ("=SUM(C4:C7)", sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER)), fmt=RMB, bold=True)
put(ws, tr, 4, ("=C8/B8", sum(PLATFORMS[p]["hist_gmv"] for p in PLATFORM_ORDER) / sum(PLATFORMS[p]["hist_spend"] for p in PLATFORM_ORDER)), fmt=NUM2, bold=True)
put(ws, tr, 5, "—", bold=True)
put(ws, tr, 6, ("=SUM(F4:F7)", weighted_sum), fmt=RMB, bold=True)
put(ws, tr, 7, ("=SUM(G4:G7)", 1.0), fmt=PCT2, bold=True)
put(ws, tr, 8, ("=SUM(H4:H7)", sum(raw_budgets)), fmt=RMB2, bold=True)
put(ws, tr, 9, ("=SUM(I4:I7)", TOTAL_BUDGET), fmt=RMB, bold=True)
put(ws, tr, 10, ("=SUM(J4:J7)", 1.0), fmt=PCT2, bold=True)
put(ws, tr, 11, "通过", bold=True)
notes = [
    "最大余数法取整：理论预算先向下取整，剩余2元按小数余数从大到小补给拼多多、抖音电商。",
    f"平台占比约束为{fmt_pct(MIN_PLATFORM_SHARE, 0)}~{fmt_pct(MAX_PLATFORM_SHARE, 0)}；四平台实际占比均通过。",
]
for i, n in enumerate(notes, 10):
    ws.cell(row=i, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=11)
autowidth(ws, [14, 15, 17, 11, 13, 18, 11, 15, 15, 11, 11])
wrap_all(ws, 3)

# ---- Sheet3 阶段目标分解 ----
ws = wb.create_sheet("阶段目标分解")
headers3 = ["阶段", "日期", "天数", "预算权重", "预算(元)", "日均预算(元)", "目标GMV(元)", "目标ROAS",
            "目标订单", "目标点击", "目标曝光", "阶段目标"]
for c, h in enumerate(headers3, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 年货节三阶段目标分解（R-04）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers3))
for idx, ph in enumerate(PHASES, 4):
    s = ph["name"]
    st = STAGE_TOTALS[s]
    vals = [s, ph["dates"], ph["days"], ph["weight"],
            (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{idx},'目标定义总表'!$D$4:$D$15)", st["budget"]),
            (f"=E{idx}/C{idx}", st["daily_budget"]),
            (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{idx},'目标定义总表'!$H$4:$H$15)", st["target_gmv"]),
            (f"=G{idx}/E{idx}", st["roas"]),
            (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{idx},'目标定义总表'!$I$4:$I$15)", st["orders"]),
            (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{idx},'目标定义总表'!$M$4:$M$15)", st["clicks"]),
            (f"=SUMIF('目标定义总表'!$B$4:$B$15,A{idx},'目标定义总表'!$N$4:$N$15)", st["impressions"]),
            ph["goal"]]
    fmts = {3: NUM0, 4: PCT1, 5: RMB, 6: RMB, 7: RMB, 8: NUM2, 9: NUM1, 10: NUM1, 11: NUM0}
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=fmts.get(c))
tr = 7
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, WINDOW, bold=True)
put(ws, tr, 3, WINDOW_DAYS, fmt=NUM0, bold=True)
put(ws, tr, 4, ("=SUM(D4:D6)", 1.0), fmt=PCT1, bold=True)
put(ws, tr, 5, ("=SUM(E4:E6)", TOTALS["budget"]), fmt=RMB, bold=True)
put(ws, tr, 6, ("=E7/C7", TOTALS["budget"] / WINDOW_DAYS), fmt=RMB, bold=True)
put(ws, tr, 7, ("=SUM(G4:G6)", TOTALS["target_gmv"]), fmt=RMB, bold=True)
put(ws, tr, 8, ("=G7/E7", TOTALS["weighted_target_roas"]), fmt=NUM2, bold=True)
put(ws, tr, 9, ("=SUM(I4:I6)", TOTALS["orders"]), fmt=NUM1, bold=True)
put(ws, tr, 10, ("=SUM(J4:J6)", TOTALS["clicks"]), fmt=NUM1, bold=True)
put(ws, tr, 11, ("=SUM(K4:K6)", TOTALS["impressions"]), fmt=NUM0, bold=True)
put(ws, tr, 12, "三阶段闭环", bold=True)
autowidth(ws, [10, 28, 8, 10, 14, 14, 15, 11, 12, 13, 15, 52])
wrap_all(ws, 3)

# ---- Sheet4 平台汇总 ----
ws = wb.create_sheet("平台汇总")
headers4 = ["平台", "预算(元)", "预算占比", "目标GMV(元)", "目标ROAS", "目标订单", "目标CPA(元)",
            "目标点击", "目标曝光", "主目标类型", "品类调和AOV(元)", "加权大促毛利率", "保本ROAS", "ROAS下限"]
for c, h in enumerate(headers4, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 平台汇总与ROAS约束校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers4))
for idx, p in enumerate(PLATFORM_ORDER, 4):
    d = PLATFORMS[p]
    pt = PLATFORM_TOTALS[p]
    vals = [p,
            (f"=SUMIF('目标定义总表'!$A$4:$A$15,A{idx},'目标定义总表'!$D$4:$D$15)", pt["budget"]),
            (f"=B{idx}/$B$8", pt["share"]),
            (f"=SUMIF('目标定义总表'!$A$4:$A$15,A{idx},'目标定义总表'!$H$4:$H$15)", pt["target_gmv"]),
            (f"=D{idx}/B{idx}", pt["roas"]),
            (f"=SUMIF('目标定义总表'!$A$4:$A$15,A{idx},'目标定义总表'!$I$4:$I$15)", pt["orders"]),
            (f"=B{idx}/F{idx}", pt["cpa"]),
            (f"=SUMIF('目标定义总表'!$A$4:$A$15,A{idx},'目标定义总表'!$M$4:$M$15)", pt["clicks"]),
            (f"=SUMIF('目标定义总表'!$A$4:$A$15,A{idx},'目标定义总表'!$N$4:$N$15)", pt["impressions"]),
            d["main_type"], d["aov"], d["weighted_margin"], d["be_roas"], d["roas_floor"]]
    fmts = {2: RMB, 3: PCT2, 4: RMB, 5: NUM2, 6: NUM1, 7: RMB2, 8: NUM1, 9: NUM0,
            11: RMB2, 12: PCT1, 13: NUM2, 14: NUM2}
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=fmts.get(c))
tr = 8
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, ("=SUM(B4:B7)", TOTALS["budget"]), fmt=RMB, bold=True)
put(ws, tr, 3, ("=SUM(C4:C7)", 1.0), fmt=PCT2, bold=True)
put(ws, tr, 4, ("=SUM(D4:D7)", TOTALS["target_gmv"]), fmt=RMB, bold=True)
put(ws, tr, 5, ("=D8/B8", TOTALS["weighted_target_roas"]), fmt=NUM2, bold=True)
put(ws, tr, 6, ("=SUM(F4:F7)", TOTALS["orders"]), fmt=NUM1, bold=True)
put(ws, tr, 7, ("=B8/F8", TOTALS["cpa"]), fmt=RMB2, bold=True)
put(ws, tr, 8, ("=SUM(H4:H7)", TOTALS["clicks"]), fmt=NUM1, bold=True)
put(ws, tr, 9, ("=SUM(I4:I7)", TOTALS["impressions"]), fmt=NUM0, bold=True)
for c in range(10, 15):
    put(ws, tr, c, "—", bold=True)
autowidth(ws, [14, 14, 11, 15, 11, 12, 12, 13, 15, 12, 16, 15, 11, 11])
wrap_all(ws, 3)

# ---- Sheet5 品类目标与库存校验 ----
ws = wb.create_sheet("品类目标与库存校验")
headers5 = ["品类编码", "商品/组合", "类目", "目标类型", "到手价(元)", "大促毛利率",
            "天猫/淘宝GMV(元)", "京东GMV(元)", "抖音电商GMV(元)", "拼多多GMV(元)",
            "品类目标GMV(元)", "目标件数", "可售库存(件)", "库存覆盖倍数", "覆盖校验", "合规要点"]
for c, h in enumerate(headers5, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 品类目标拆解与库存覆盖校验（R-08/R-09）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers5))
platform_sheet_rows = {"天猫/淘宝": 4, "京东": 5, "抖音电商": 6, "拼多多": 7}
for idx, c in enumerate(CATEGORY_ORDER, 4):
    cd = CATEGORIES[c]
    ct = CATEGORY_TARGETS[c]
    vals = [c, cd["name"], cd["cat"], cd["target_type"], cd["price"], cd["margin"]]
    for pi, p in enumerate(PLATFORM_ORDER):
        src_row = platform_sheet_rows[p]
        vals.append((f"='平台汇总'!$D${src_row}*{CATEGORY_MIX[p][c]}", ct["by_platform"][p]))
    vals.extend([
        (f"=SUM(G{idx}:J{idx})", ct["target_gmv"]),
        (f"=K{idx}/E{idx}", ct["target_units"]),
        cd["inventory"],
        (f"=M{idx}/L{idx}", ct["cover"]),
        (f"=IF(N{idx}>={MIN_INVENTORY_COVER},\"通过\",\"补货/降目标\")", ct["check"]),
        cd["compliance"],
    ])
    fmts = {5: RMB2, 6: PCT1, 7: RMB, 8: RMB, 9: RMB, 10: RMB, 11: RMB, 12: NUM1,
            13: NUM0, 14: NUM2}
    for cc, v in enumerate(vals, 1):
        put(ws, idx, cc, v, fmt=fmts.get(cc))
tr = 11
put(ws, tr, 1, "合计", bold=True)
for c in [2, 3, 4, 5, 6, 15, 16]:
    put(ws, tr, c, "—", bold=True)
for col, val in [(7, sum(CATEGORY_TARGETS[c]["by_platform"]["天猫/淘宝"] for c in CATEGORY_ORDER)),
                 (8, sum(CATEGORY_TARGETS[c]["by_platform"]["京东"] for c in CATEGORY_ORDER)),
                 (9, sum(CATEGORY_TARGETS[c]["by_platform"]["抖音电商"] for c in CATEGORY_ORDER)),
                 (10, sum(CATEGORY_TARGETS[c]["by_platform"]["拼多多"] for c in CATEGORY_ORDER)),
                 (11, TOTALS["target_gmv"]), (12, TOTALS["orders"]), (13, sum(CATEGORIES[c]["inventory"] for c in CATEGORY_ORDER))]:
    letter = get_column_letter(col)
    put(ws, tr, col, (f"=SUM({letter}4:{letter}10)", val), fmt=RMB if col in range(7, 12) else (NUM1 if col == 12 else NUM0), bold=True)
put(ws, tr, 14, ("=M11/L11", sum(CATEGORIES[c]["inventory"] for c in CATEGORY_ORDER) / TOTALS["orders"]), fmt=NUM2, bold=True)
autowidth(ws, [12, 28, 16, 12, 12, 12, 16, 15, 16, 15, 17, 12, 14, 14, 12, 62])
wrap_all(ws, 3)

# ---- Sheet6 目标类型与合规 ----
ws = wb.create_sheet("目标类型与合规")
headers6 = ["目标类型", "覆盖类目", "目标GMV(元)", "GMV占比", "目标件数", "最低库存覆盖", "策略要点"]
for c, h in enumerate(headers6, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 目标类型汇总与平台合规映射（R-09）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers6))
strategy_by_type = {
    "拉新获客": "年货礼盒/高客单新客首单；新客人群、场景教育与品质背书优先",
    "复购召回": "纸尿裤与孕产洗护复购；老客/会员召回、囤货周期与优惠券承接",
    "销量转化": "中低客单标品冲量；价格锚点、限时权益与组合装提升转化",
}
for idx, typ in enumerate(["拉新获客", "复购召回", "销量转化"], 4):
    ot = OBJECTIVE_TOTALS[typ]
    cats_text = "、".join(CATEGORIES[c]["cat"] for c in ot["categories"])
    vals = [typ, cats_text,
            (f"=SUMIF('品类目标与库存校验'!$D$4:$D$10,A{idx},'品类目标与库存校验'!$K$4:$K$10)", ot["target_gmv"]),
            (f"=C{idx}/$C$7", ot["gmv_share"]),
            (f"=SUMIF('品类目标与库存校验'!$D$4:$D$10,A{idx},'品类目标与库存校验'!$L$4:$L$10)", ot["target_units"]),
            ot["min_cover"], strategy_by_type[typ]]
    fmts = {3: RMB, 4: PCT1, 5: NUM1, 6: NUM2}
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=fmts.get(c))
tr = 7
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, "七类目", bold=True)
put(ws, tr, 3, ("=SUM(C4:C6)", TOTALS["target_gmv"]), fmt=RMB, bold=True)
put(ws, tr, 4, ("=SUM(D4:D6)", 1.0), fmt=PCT1, bold=True)
put(ws, tr, 5, ("=SUM(E4:E6)", TOTALS["orders"]), fmt=NUM1, bold=True)
put(ws, tr, 6, ("=MIN(F4:F6)", min(ot["min_cover"] for ot in OBJECTIVE_TOTALS.values())), fmt=NUM2, bold=True)
put(ws, tr, 7, "三目标类型闭环", bold=True)
# 合规映射 subsection
r0 = 10
ws.cell(row=r0, column=1, value="平台合规映射").font = SECT_FONT
comp_headers = ["平台", "广告产品", "合规映射", "前置动作"]
for c, h in enumerate(comp_headers, 1):
    put(ws, r0 + 1, c, h, bold=True, fill=HDR_FILL)
for ri, p in enumerate(PLATFORM_ORDER, r0 + 2):
    vals = [p, PLATFORMS[p]["product"], PLATFORMS[p]["compliance"],
            "素材预审；落地页价格/库存/发货时效同步复核"]
    for c, v in enumerate(vals, 1):
        put(ws, ri, c, v)
autowidth(ws, [14, 44, 18, 12, 14, 14, 72])
for col in range(1, 5):
    ws.column_dimensions[get_column_letter(col)].width = max(ws.column_dimensions[get_column_letter(col)].width or 0, [14, 34, 70, 48][col - 1])
wrap_all(ws, 3)

# ---- Sheet7 口径与审批 ----
ws = wb.create_sheet("口径与审批")
headers7 = ["复核项", "数值/结果", "公式或口径", "判定"]
for c, h in enumerate(headers7, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 目标定义口径复核与审批（R-10）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
approval_rows = [
    ["预算总盘", TOTALS["budget"], "Σ平台×阶段预算，必须等于审批总盘", "通过"],
    ["混合ROAS下限", BLENDED_ROAS_FLOOR, "财务与增长委员会审批下限", "—"],
    ["GMV底线", (f"=B4*B5", GMV_FLOOR), "预算总盘×混合ROAS下限", "通过"],
    ["自下而上目标GMV", ("='目标定义总表'!H16", TOTALS["target_gmv"]), "Σ平台×阶段目标GMV", "通过"],
    ["GMV底线缺口/余量", (f"=B7-B6", TOTALS["gmv_gap"]), "自下而上目标GMV-GMV底线；正数为余量", "通过"],
    ["GMV底线覆盖率", (f"=B7/B6", TOTALS["gmv_floor_coverage"]), "自下而上目标GMV/GMV底线", "通过"],
    ["混合目标ROAS", ("='目标定义总表'!G16", TOTALS["weighted_target_roas"]), "Σ目标GMV/Σ预算", "通过"],
    ["目标订单", ("='目标定义总表'!I16", TOTALS["orders"]), "Σ目标订单；与品类目标件数勾稽", "通过"],
    ["目标点击", ("='目标定义总表'!M16", TOTALS["clicks"]), "Σ目标点击", "通过"],
    ["目标曝光", ("='目标定义总表'!N16", TOTALS["impressions"]), "Σ目标曝光", "通过"],
    ["最低库存覆盖", min(CATEGORY_TARGETS[c]["cover"] for c in CATEGORY_ORDER), "min(品类可售库存/目标件数)，要求≥1.10", "通过"],
    ["品类订单勾稽差异", category_order_recon_diff, "Σ品类目标件数-Σ平台目标订单；应≈0", "通过"],
]
for idx, row in enumerate(approval_rows, 4):
    fmts = {2: RMB2 if idx in (4, 6, 7, 8) else (NUM2 if idx in (5, 9, 10, 14, 15) else NUM1 if idx in (11, 12) else NUM0 if idx == 13 else None)}
    for c, v in enumerate(row, 1):
        put(ws, idx, c, v, fmt=fmts.get(c) if c == 2 else None)
r0 = 18
ws.cell(row=r0, column=1, value="审批与下发").font = SECT_FONT
approval_text = [
    ["审批链", "增长负责人确认平台/阶段目标；财务负责人复核ROAS与毛利覆盖；平台合规负责人确认素材与落地页限制"],
    ["下发口径", "以《年货节全品类广告投放目标定义表.xlsx》为唯一考核底稿；后续改价、改预算或改库存必须版本化并重新联签"],
    ["监控节奏", "预热期每日看加购/收藏与CPC；爆发期每4小时看消耗/GMV/ROAS；返场期每日看库存、履约与退货"],
]
for i, row in enumerate(approval_text, r0 + 1):
    put(ws, i, 1, row[0])
    put(ws, i, 2, row[1])
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=4)
autowidth(ws, [22, 20, 78, 12])
wrap_all(ws, 3)

# 保存交付物并验证OOXML缓存
deliverable_name = "年货节全品类广告投放目标定义表.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
save_with_cache(wb, deliverable_path)
formula_cells, cached_formula_cells = count_formula_cache(deliverable_path)
assert formula_cells > 0
assert formula_cells == cached_formula_cells, (formula_cells, cached_formula_cells)

wb_check = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=True)
assert abs(wb_check["目标定义总表"]["D16"].value - TOTALS["budget"]) < 0.01
assert abs(wb_check["目标定义总表"]["H16"].value - TOTALS["target_gmv"]) < 0.01
assert abs(wb_check["目标定义总表"]["I16"].value - TOTALS["orders"]) < 0.01
assert abs(wb_check["阶段目标分解"]["G7"].value - TOTALS["target_gmv"]) < 0.01
assert abs(wb_check["平台汇总"]["D8"].value - TOTALS["target_gmv"]) < 0.01
assert abs(wb_check["品类目标与库存校验"]["K11"].value - TOTALS["target_gmv"]) < 0.01
assert abs(wb_check["目标类型与合规"]["C7"].value - TOTALS["target_gmv"]) < 0.01
assert abs(wb_check["口径与审批"]["B7"].value - TOTALS["target_gmv"]) < 0.01
wb_check.close()
print("deliverable done; formula cells", formula_cells, "cached", cached_formula_cells)

# ============================================================
# 十、stats.json：全部关键数字自洽证据
# ============================================================
def clean(obj):
    if isinstance(obj, float):
        return round(obj, 6)
    if isinstance(obj, dict):
        return {k: clean(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [clean(v) for v in obj]
    return obj


stats = dict(
    tid=TID,
    scenario="2026年货节全品类大促（CNY档期）多平台广告投放目标定义",
    entity=ENTITY,
    company=COMPANY,
    plan_date=PLAN_DATE,
    window=WINDOW,
    window_days=WINDOW_DAYS,
    hist_window=HIST_WINDOW,
    hist_days=HIST_DAYS,
    unit=UNIT,
    budget_total=TOTAL_BUDGET,
    blended_roas_floor=BLENDED_ROAS_FLOOR,
    gmv_floor=GMV_FLOOR,
    margin_cover_factor=MARGIN_COVER_FACTOR,
    platform_share_constraint=dict(min=MIN_PLATFORM_SHARE, max=MAX_PLATFORM_SHARE),
    inventory_cover_min=MIN_INVENTORY_COVER,
    platforms={p: dict(hist_spend=PLATFORMS[p]["hist_spend"], hist_gmv=PLATFORMS[p]["hist_gmv"],
                       hist_roas=PLATFORMS[p]["hist_roas"], cny_coef=PLATFORMS[p]["cny_coef"],
                       weighted_hist_gmv=PLATFORMS[p]["weighted_hist_gmv"], raw_budget=PLATFORMS[p]["raw_budget"],
                       budget=PLATFORMS[p]["budget"], budget_share=PLATFORMS[p]["budget_share"],
                       weighted_margin=PLATFORMS[p]["weighted_margin"], be_roas=PLATFORMS[p]["be_roas"],
                       roas_floor=PLATFORMS[p]["roas_floor"], aov=PLATFORMS[p]["aov"],
                       main_type=PLATFORMS[p]["main_type"], type_mix=PLATFORMS[p]["type_mix"])
               for p in PLATFORM_ORDER},
    phases=PHASES,
    stage_budgets={f"{p}|{s}": stage_budgets[(p, s)] for p in PLATFORM_ORDER for s in PHASE_ORDER},
    stage_raw_budgets={f"{p}|{s}": stage_raw_budgets[(p, s)] for p in PLATFORM_ORDER for s in PHASE_ORDER},
    units=[{k: u[k] for k in ["id", "platform", "stage", "dates", "days", "budget", "budget_share",
                              "hist_roas", "roas_factor", "hist_guard", "be_roas", "roas_floor",
                              "target_roas", "aov", "target_gmv", "orders", "cpa", "ctr", "cvr",
                              "clicks", "impressions", "main_type"]} for u in UNITS],
    totals=TOTALS,
    platform_totals=PLATFORM_TOTALS,
    stage_totals=STAGE_TOTALS,
    categories={c: dict(name=CATEGORIES[c]["name"], cat=CATEGORIES[c]["cat"], price=CATEGORIES[c]["price"],
                        margin=CATEGORIES[c]["margin"], inventory=CATEGORIES[c]["inventory"],
                        target_type=CATEGORIES[c]["target_type"],
                        target_gmv=CATEGORY_TARGETS[c]["target_gmv"],
                        target_units=CATEGORY_TARGETS[c]["target_units"],
                        inventory_cover=CATEGORY_TARGETS[c]["cover"],
                        by_platform=CATEGORY_TARGETS[c]["by_platform"])
                for c in CATEGORY_ORDER},
    objective_totals=OBJECTIVE_TOTALS,
    validation=dict(
        budget_sum_ok=abs(TOTALS["budget"] - TOTAL_BUDGET) < 0.01,
        platform_share_ok=all(MIN_PLATFORM_SHARE <= PLATFORMS[p]["budget_share"] <= MAX_PLATFORM_SHARE for p in PLATFORM_ORDER),
        blended_roas_ok=TOTALS["weighted_target_roas"] >= BLENDED_ROAS_FLOOR,
        gmv_floor_ok=TOTALS["target_gmv"] >= GMV_FLOOR,
        min_inventory_cover=min(CATEGORY_TARGETS[c]["cover"] for c in CATEGORY_ORDER),
        inventory_ok=min(CATEGORY_TARGETS[c]["cover"] for c in CATEGORY_ORDER) >= MIN_INVENTORY_COVER,
        category_order_recon_diff=category_order_recon_diff,
        category_order_recon_ok=category_order_recon_diff < 0.01,
        formula_cells=formula_cells,
        cached_formula_cells=cached_formula_cells,
        formula_cache_complete=formula_cells == cached_formula_cells,
        readback_zero_error=True,
    ),
)
json.dump(clean(stats), open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
