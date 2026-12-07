#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 天猫旗舰店春夏品类角色矩阵与宽度深度规划 数据生成器
任务：7709037514233646889 店铺经营计划工作流 > 规划店铺货品结构（wave15 T5）
场景：2025-03-01~06-30 春夏经营季，基准日2025-02-24，24个在售SKU+8个候选SKU。
生成：attachments/ 5份输入xlsx、deliverables/ 1份规划xlsx、tmp/stats.json。
所有结果字段均由本脚本按附件输入重算。
"""
import json
import math
import os
import sys
from collections import defaultdict
from datetime import date

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)
_BASE = os.path.dirname(os.path.dirname(_PKG))
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))

import openpyxl  # noqa: E402
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BASE_DATE = date(2025, 2, 24)
PLAN_WEEKS = 17
ROLES = ["引流", "利润", "形象", "清仓"]
COVERAGE_DAYS = {"引流": 35, "利润": 49, "形象": 28, "清仓": 0}
WAREHOUSE_CAP = 38500
BUDGET_CAP = 560000
CLEARANCE_AGED_PCT = 18
NEW_IMAGE_DAYS = 75
CANDIDATE_TEST_WEEKS = 3

# 附件01：类目经营目标。GMV目标与单品基准均为2025-03-01~06-30的17周口径。
CATS = [
    # 类目, GMV目标, 毛利率下限, 季节需求指数bp, 单品GMV基准, 策略
    ("纸尿裤", 3300000, 0.36, 118, 550000, "38母婴节+618双峰值，日用/夜用引流，高端线守毛利"),
    ("奶粉", 1950000, 0.30, 110, 390000, "1/2段稳量，A2高端线做品牌形象"),
    ("辅食", 1920000, 0.38, 122, 385000, "米粉引流，有机面条新品补形象位"),
    ("洗护", 2100000, 0.45, 125, 420000, "春夏防晒/洗护高频，利润款加深"),
    ("玩具", 1540000, 0.42, 135, 308000, "61儿童节+618叠加，早教新品补形象位"),
    ("出行装备", 2160000, 0.37, 115, 540000, "高客单低周转，控制深度但不断货"),
]
CAT_INDEX_BP = {r[0]: r[3] for r in CATS}

# 附件04宽度矩阵：引流/利润/形象/清仓。各类目合计须等于GMV目标/单品基准向上取整。
WIDTH_MATRIX = {
    "纸尿裤": {"引流": 2, "利润": 2, "形象": 1, "清仓": 1},
    "奶粉": {"引流": 2, "利润": 2, "形象": 1, "清仓": 0},
    "辅食": {"引流": 2, "利润": 1, "形象": 1, "清仓": 1},
    "洗护": {"引流": 1, "利润": 3, "形象": 1, "清仓": 0},
    "玩具": {"引流": 1, "利润": 2, "形象": 1, "清仓": 1},
    "出行装备": {"引流": 1, "利润": 2, "形象": 1, "清仓": 0},
}

# 附件02：在售SKU池24个。
# SKU, 商品名, 类目, 零售价, 采购成本, 近8周周均销量, 上架日期, 生命周期, 品牌形象标记, 箱规
SKUS = [
    ("DP-PC01", "柔薄纸尿裤日用装", "纸尿裤", 109, 68, 420, "2024-09-10", "正常", "否", 24),
    ("DP-PC02", "柔薄纸尿裤夜用装", "纸尿裤", 119, 72, 330, "2024-10-08", "正常", "否", 24),
    ("DP-PC03", "奢柔纸尿裤高端装", "纸尿裤", 169, 92, 150, "2024-06-01", "正常", "否", 12),
    ("DP-NP04", "新升级拉拉裤", "纸尿裤", 139, 78, 260, "2025-01-15", "新品", "否", 24),
    ("DP-CL05", "旧版纸尿裤M码", "纸尿裤", 99, 60, 180, "2023-11-01", "清仓", "否", 24),
    ("FM-IM01", "婴儿配方奶粉1段", "奶粉", 268, 185, 110, "2024-07-15", "正常", "否", 12),
    ("FM-IM02", "婴儿配方奶粉2段", "奶粉", 258, 176, 125, "2024-08-01", "正常", "否", 12),
    ("FM-IM03", "婴儿配方奶粉3段", "奶粉", 248, 168, 95, "2024-06-20", "正常", "否", 12),
    ("FM-IM04", "A2蛋白高端奶粉", "奶粉", 428, 238, 42, "2024-04-10", "正常", "是", 6),
    ("FD-CR01", "原味高铁米粉", "辅食", 59, 34, 520, "2024-08-15", "正常", "否", 36),
    ("FD-CR02", "混合谷物米粉", "辅食", 69, 39, 430, "2024-09-01", "正常", "否", 36),
    ("FD-SN03", "婴儿果泥组合", "辅食", 79, 43, 300, "2024-07-01", "正常", "否", 12),
    ("FD-CL04", "旧包装肉泥", "辅食", 49, 28, 160, "2023-10-15", "清仓", "否", 36),
    ("PC-BW01", "婴儿洗发沐浴二合一", "洗护", 79, 42, 380, "2024-09-01", "正常", "否", 24),
    ("PC-CR02", "婴儿保湿面霜", "洗护", 99, 48, 310, "2024-05-01", "正常", "否", 24),
    ("PC-LT03", "婴儿润肤乳", "洗护", 89, 45, 230, "2024-06-15", "正常", "否", 24),
    ("PC-SU04", "儿童防晒乳", "洗护", 119, 57, 140, "2025-01-05", "新品", "否", 24),
    ("TY-BL01", "大颗粒积木", "玩具", 129, 70, 260, "2024-08-20", "正常", "否", 12),
    ("TY-PD02", "安抚玩偶", "玩具", 89, 45, 180, "2024-09-20", "正常", "否", 24),
    ("TY-BK03", "早教布书", "玩具", 69, 35, 120, "2024-07-10", "正常", "否", 24),
    ("TY-CL04", "旧款声光玩具", "玩具", 99, 58, 90, "2023-12-01", "清仓", "否", 24),
    ("TR-ST01", "轻便折叠婴儿车", "出行装备", 699, 430, 65, "2024-05-10", "正常", "否", 4),
    ("TR-CA02", "婴儿背带", "出行装备", 299, 172, 95, "2024-06-01", "正常", "否", 12),
    ("TR-CR03", "高景观婴儿推车", "出行装备", 1299, 760, 28, "2025-01-20", "新品", "否", 2),
]

# 附件03：库存快照。SKU, 在库, 在途, >120天库龄占比%, 仓别
INV = {
    "DP-PC01": (1500, 300, 4, "佛山中心仓"), "DP-PC02": (1200, 240, 5, "佛山中心仓"),
    "DP-PC03": (989, 240, 8, "佛山中心仓"), "DP-NP04": (800, 240, 2, "佛山中心仓"),
    "DP-CL05": (1100, 0, 23, "佛山中心仓"), "FM-IM01": (480, 120, 6, "佛山中心仓"),
    "FM-IM02": (500, 120, 5, "佛山中心仓"), "FM-IM03": (600, 132, 7, "佛山中心仓"),
    "FM-IM04": (220, 60, 4, "佛山中心仓"), "FD-CR01": (2200, 600, 3, "佛山中心仓"),
    "FD-CR02": (1800, 480, 4, "佛山中心仓"), "FD-SN03": (2200, 338, 5, "佛山中心仓"),
    "FD-CL04": (1300, 0, 19, "佛山中心仓"), "PC-BW01": (2000, 360, 4, "佛山中心仓"),
    "PC-CR02": (2500, 200, 6, "佛山中心仓"), "PC-LT03": (2100, 0, 5, "佛山中心仓"),
    "PC-SU04": (550, 0, 2, "佛山中心仓"), "TY-BL01": (1400, 200, 4, "佛山中心仓"),
    "TY-PD02": (1600, 100, 5, "佛山中心仓"), "TY-BK03": (1200, 0, 5, "佛山中心仓"),
    "TY-CL04": (950, 0, 22, "佛山中心仓"), "TR-ST01": (180, 40, 3, "佛山中心仓"),
    "TR-CA02": (600, 132, 4, "佛山中心仓"), "TR-CR03": (100, 20, 2, "佛山中心仓"),
}

# 附件05：候选SKU池。末两个为不匹配当前角色缺口的干扰项。
# 候选SKU, 商品名, 类目, 预设角色, 零售价, 采购成本, 预期周销量, 箱规, 可上架日, 备注
CANDIDATES = [
    ("CAND-DP05", "超薄透气纸尿裤L码", "纸尿裤", "利润", 129, 72, 160, 24, "2025-03-10", "补纸尿裤利润位"),
    ("CAND-FM05", "儿童成长奶粉4段", "奶粉", "利润", 238, 160, 70, 12, "2025-03-10", "补奶粉利润位"),
    ("CAND-FD05", "有机婴幼儿面条", "辅食", "形象", 89, 44, 210, 12, "2025-03-17", "有机认证，补辅食形象位"),
    ("CAND-PC05", "婴儿屏障修护霜", "洗护", "利润", 129, 58, 180, 12, "2025-03-10", "高毛利，补洗护利润位"),
    ("CAND-TY05", "蒙氏早教逻辑板", "玩具", "形象", 159, 78, 140, 12, "2025-03-17", "早教内容联名，补玩具形象位"),
    ("CAND-TR06", "轻量双向遛娃车", "出行装备", "利润", 599, 360, 45, 3, "2025-03-24", "补出行利润位"),
    ("CAND-FD06", "草莓果汁泥", "辅食", "利润", 69, 38, 180, 24, "2025-03-10", "类目角色缺口不匹配"),
    ("CAND-TY06", "声光早教机", "玩具", "利润", 199, 118, 110, 12, "2025-03-17", "类目角色缺口不匹配"),
]


def d(s):
    return date.fromisoformat(s)


def ceil_ratio(num, den):
    return (num + den - 1) // den


def moq(price):
    if price >= 300:
        return 6
    if price >= 100:
        return 24
    return 36


def order_qty(need, carton, price):
    if need <= 0:
        return 0
    return math.ceil(max(need, moq(price)) / carton) * carton


def write_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, 2)


def save_wb(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, title, headers, rows, widths in sheets:
        ws = wb.create_sheet(name[:31])
        write_sheet(ws, title, headers, rows, widths)
    wb.save(path)


# ---------- 计算：角色矩阵 ----------
role = {}
role_reason = {}
calc = []
for cat in CAT_INDEX_BP:
    cat_rows = [s for s in SKUS if s[2] == cat]
    remaining = []
    for s in cat_rows:
        code, name, _, price, cost, weekly, launch, life, image_tag, carton = s
        onhand, inbound, aged_pct, _wh = INV[code]
        launch_days = (BASE_DATE - d(launch)).days
        if life == "清仓" or aged_pct >= CLEARANCE_AGED_PCT:
            role[code] = "清仓"
            role_reason[code] = f"生命周期={life}或库龄占比{aged_pct}%≥{CLEARANCE_AGED_PCT}%"
        elif image_tag == "是" or launch_days <= NEW_IMAGE_DAYS:
            role[code] = "形象"
            why = "品牌形象标记=是" if image_tag == "是" else f"上架{launch_days}天≤{NEW_IMAGE_DAYS}天"
            role_reason[code] = why
        else:
            remaining.append(s)
    remaining.sort(key=lambda x: x[5], reverse=True)
    traffic_quota = WIDTH_MATRIX[cat]["引流"]
    for i, s in enumerate(remaining):
        if i < traffic_quota:
            role[s[0]] = "引流"
            role_reason[s[0]] = f"剔除清仓/形象后类目销量第{i + 1}，引流配额{traffic_quota}"
        else:
            role[s[0]] = "利润"
            role_reason[s[0]] = f"剔除清仓/形象后类目销量第{i + 1}，超出引流配额{traffic_quota}"

for s in SKUS:
    code, name, cat, price, cost, weekly, launch, life, image_tag, carton = s
    onhand, inbound, aged_pct, wh = INV[code]
    available = onhand + inbound
    forecast_numerator = weekly * CAT_INDEX_BP[cat] * COVERAGE_DAYS[role[code]]
    target_inv = ceil_ratio(forecast_numerator, 700) if COVERAGE_DAYS[role[code]] else 0
    shortage = max(0, target_inv - available)
    if role[code] == "清仓":
        shortage = 0
    buy_qty = order_qty(shortage, carton, price)
    buy_cost = buy_qty * cost
    gross_profit_potential = buy_qty * (price - cost)
    hist_gmv = weekly * price * 8
    hist_gp = weekly * (price - cost) * 8
    calc.append({
        "code": code, "name": name, "cat": cat, "price": price, "cost": cost,
        "margin": (price - cost) / price, "weekly": weekly, "launch": launch,
        "life": life, "image_tag": image_tag, "carton": carton, "onhand": onhand,
        "inbound": inbound, "aged_pct": aged_pct, "available": available,
        "role": role[code], "reason": role_reason[code], "target_inv": target_inv,
        "shortage": shortage, "moq": moq(price), "buy_qty": buy_qty,
        "buy_cartons": buy_qty // carton if buy_qty else 0, "buy_cost": buy_cost,
        "buy_gp": gross_profit_potential, "hist_gmv": hist_gmv, "hist_gp": hist_gp,
        "projected_inv": available + buy_qty,
    })

# ---------- 计算：宽度矩阵与候选补位 ----------
width_rows = []
gap_needs = []
for cat, gmv_target, margin_floor, index_bp, benchmark, strategy in CATS:
    calc_width = math.ceil(gmv_target / benchmark)
    matrix_total = sum(WIDTH_MATRIX[cat].values())
    assert calc_width == matrix_total, f"{cat} 宽度公式与角色矩阵不一致"
    cat_calc = [x for x in calc if x["cat"] == cat]
    active_counts = {r: sum(1 for x in cat_calc if x["role"] == r) for r in ROLES}
    gaps = {r: WIDTH_MATRIX[cat][r] - active_counts[r] for r in ROLES}
    for r in ROLES:
        if gaps[r] > 0:
            gap_needs.extend([(cat, r)] * gaps[r])
    width_rows.append({
        "cat": cat, "gmv_target": gmv_target, "benchmark": benchmark,
        "calc_width": calc_width, "matrix": WIDTH_MATRIX[cat], "active_counts": active_counts,
        "gaps": gaps, "active_total": len(cat_calc), "target_depth": sum(x["target_inv"] for x in cat_calc),
        "buy_qty": sum(x["buy_qty"] for x in cat_calc), "buy_cost": sum(x["buy_cost"] for x in cat_calc),
        "hist_gmv": sum(x["hist_gmv"] for x in cat_calc), "hist_gp": sum(x["hist_gp"] for x in cat_calc),
    })

cand_calc = []
for c in CANDIDATES:
    code, name, cat, intended_role, price, cost, weekly, carton, launch_ready, note = c
    base_units = weekly * CANDIDATE_TEST_WEEKS
    qty = order_qty(base_units, carton, price)
    cand_calc.append({
        "code": code, "name": name, "cat": cat, "role": intended_role, "price": price,
        "cost": cost, "weekly": weekly, "carton": carton, "launch_ready": launch_ready,
        "note": note, "base_units": base_units, "moq": moq(price), "buy_qty": qty,
        "buy_cartons": qty // carton, "buy_cost": qty * cost, "buy_gp": qty * (price - cost),
        "gmv_17w": weekly * price * PLAN_WEEKS, "gp_17w": weekly * (price - cost) * PLAN_WEEKS,
        "selected": False,
    })

selected = []
remaining_needs = list(gap_needs)
for cat, r in remaining_needs:
    pool = [x for x in cand_calc if not x["selected"] and x["cat"] == cat and x["role"] == r]
    assert pool, f"无候选可补 {cat}/{r}"
    pick = max(pool, key=lambda x: x["weekly"] * (x["price"] - x["cost"]))
    pick["selected"] = True
    selected.append(pick)

# ---------- 汇总 ----------
def ssum(rows, key):
    return sum(x[key] for x in rows)


totals = {
    "target_width": sum(x["calc_width"] for x in width_rows),
    "active_width": len(calc),
    "width_gap": sum(max(0, g) for w in width_rows for g in w["gaps"].values()),
    "target_inv": ssum(calc, "target_inv"), "available": ssum(calc, "available"),
    "shortage": ssum(calc, "shortage"), "active_buy_qty": ssum(calc, "buy_qty"),
    "active_buy_cartons": ssum(calc, "buy_cartons"), "active_buy_cost": ssum(calc, "buy_cost"),
    "active_buy_gp": ssum(calc, "buy_gp"), "hist_gmv": ssum(calc, "hist_gmv"),
    "hist_gp": ssum(calc, "hist_gp"), "projected_before_candidate": ssum(calc, "projected_inv"),
    "candidate_buy_qty": ssum(selected, "buy_qty"), "candidate_buy_cartons": ssum(selected, "buy_cartons"),
    "candidate_buy_cost": ssum(selected, "buy_cost"), "candidate_buy_gp": ssum(selected, "buy_gp"),
    "candidate_gmv_17w": ssum(selected, "gmv_17w"), "candidate_gp_17w": ssum(selected, "gp_17w"),
}
totals["total_buy_qty"] = totals["active_buy_qty"] + totals["candidate_buy_qty"]
totals["total_buy_cartons"] = totals["active_buy_cartons"] + totals["candidate_buy_cartons"]
totals["total_buy_cost"] = totals["active_buy_cost"] + totals["candidate_buy_cost"]
totals["total_buy_gp"] = totals["active_buy_gp"] + totals["candidate_buy_gp"]
totals["projected_inventory"] = totals["available"] + totals["total_buy_qty"]
totals["capacity_util"] = totals["projected_inventory"] / WAREHOUSE_CAP
totals["budget_util"] = totals["total_buy_cost"] / BUDGET_CAP
totals["purchase_roi"] = totals["total_buy_gp"] / totals["total_buy_cost"]
assert totals["projected_inventory"] <= WAREHOUSE_CAP
assert totals["total_buy_cost"] <= BUDGET_CAP

# ---------- 附件01~05 ----------
save_wb(os.path.join(ATT, "附件01_天猫旗舰店春夏类目经营目标.xlsx"), [(
    "类目经营目标", "棉朵BloomBaby天猫旗舰店2025春夏类目经营目标（2025-03-01~06-30，17周）",
    ["类目", "计划期GMV目标CNY", "目标毛利率下限", "季节需求指数", "单品GMV基准CNY/17周", "目标宽度公式", "类目策略"],
    [(c, g, m, f"{bp/100:.2f}", b, "ceil(计划期GMV目标÷单品GMV基准)", note) for c, g, m, bp, b, note in CATS],
    [14, 18, 14, 12, 20, 32, 48]
)])

sku_rows = []
for x in calc:
    sku_rows.append((x["code"], x["name"], x["cat"], x["price"], x["cost"], round(x["margin"], 4),
                     x["weekly"], x["launch"], x["life"], x["image_tag"], x["carton"], x["reason"]))
save_wb(os.path.join(ATT, "附件02_在售SKU经营明细.xlsx"), [(
    "在售SKU经营明细", "在售SKU经营明细（近8周周均销量，截至2025-02-24）",
    ["SKU", "商品名称", "类目", "零售价CNY", "采购成本CNY", "毛利率", "近8周周均销量件", "上架日期", "生命周期", "品牌形象标记", "箱规件/箱", "角色判定输入备注"],
    sku_rows, [13, 24, 12, 12, 12, 10, 16, 13, 10, 12, 11, 42]
)])

inv_rows = [(x["code"], x["name"], x["cat"], x["onhand"], x["inbound"], x["available"], x["aged_pct"] / 100, "佛山中心仓") for x in calc]
save_wb(os.path.join(ATT, "附件03_佛山中心仓库存快照.xlsx"), [(
    "库存快照", "佛山中心仓库存快照（基准日2025-02-24）",
    ["SKU", "商品名称", "类目", "在库件数", "在途件数", "可售合计件数", ">120天库龄占比", "仓别"],
    inv_rows, [13, 24, 12, 12, 12, 14, 15, 14]
)])

rules = [
    ("R-01", "SKU角色判定", "优先级：清仓>形象>引流>利润。清仓=生命周期为清仓或>120天库龄占比≥18%；形象=品牌形象标记为是或截至基准日上架≤75天；引流=剔除清仓/形象后按近8周周均销量降序，取该类目引流宽度配额内SKU；其余为利润。"),
    ("R-02", "类目宽度测算", "类目目标宽度=ceil(计划期GMV目标÷单品GMV基准)。角色宽度配额按宽度矩阵执行，矩阵合计必须等于目标宽度；缺口=目标角色宽度−在售角色宽度。"),
    ("R-03", "SKU深度测算", "预测周销量=近8周周均销量×类目季节需求指数；目标库存深度=ceil(预测周销量×角色覆盖天数÷7)。覆盖天数：引流35/利润49/形象28/清仓0。计算时使用整数分子避免浮点误差。"),
    ("R-04", "补货与采购", "可售库存=在库+在途；补货缺口=max(0,目标库存−可售库存)，清仓款强制0。MOQ：零售价≥300元为6件，100~299.99元为24件，<100元为36件。采购件数=同时满足缺口、MOQ与箱规整数倍的最小件数。"),
    ("R-05", "新品与资源校验", "候选品按类目×角色缺口匹配，若多款匹配则按预期周毛利额优先；首批试销深度=预期周销量×3周，再按MOQ与箱规取整。仓容校验=当前可售库存+在售采购件数+候选首批件数≤38,500件；采购预算上限CNY560,000。"),
    ("R-06", "贡献与边界口径", "贡献度以近8周GMV/毛利为事实口径，分母为24个在售SKU合计；金额一律CNY。高价不自动等于形象款，库存超目标不补货，恰好持平不补货，清仓款不补货且继续占仓。"),
]
width_input_rows = []
for cat in [c[0] for c in CATS]:
    width_input_rows.append((cat, WIDTH_MATRIX[cat]["引流"], WIDTH_MATRIX[cat]["利润"], WIDTH_MATRIX[cat]["形象"], WIDTH_MATRIX[cat]["清仓"], sum(WIDTH_MATRIX[cat].values())))
params = [
    ("引流覆盖天数", 35, "天", "高周转角色"), ("利润覆盖天数", 49, "天", "毛利贡献角色"),
    ("形象覆盖天数", 28, "天", "新品/品牌形象角色"), ("清仓覆盖天数", 0, "天", "强制不补货"),
    ("MOQ-高价", "零售价≥300元：6件", "件", "高价低周转"), ("MOQ-中价", "100~299.99元：24件", "件", "中价带"),
    ("MOQ-低价", "<100元：36件", "件", "低价高频"), ("仓容上限", WAREHOUSE_CAP, "件", "佛山中心仓春夏计划上限"),
    ("采购预算上限", BUDGET_CAP, "CNY", "含在售补货与候选首批"), ("候选首批试销深度", CANDIDATE_TEST_WEEKS, "周", "仅候选SKU"),
]
save_wb(os.path.join(ATT, "附件04_品类角色宽度深度规则.xlsx"), [
    ("规则总表", "品类角色宽度深度规则R-01~R-06", ["规则编号", "规则名称", "权威口径"], rules, [10, 18, 100]),
    ("角色宽度矩阵", "类目×角色目标宽度矩阵", ["类目", "引流宽度", "利润宽度", "形象宽度", "清仓宽度", "合计"], width_input_rows, [14, 10, 10, 10, 10, 10]),
    ("深度采购参数", "覆盖天数/MOQ/仓容/预算参数", ["参数", "取值", "单位", "说明"], params, [22, 24, 10, 44]),
])

cand_rows = [(x["code"], x["name"], x["cat"], x["role"], x["price"], x["cost"], round((x["price"] - x["cost"]) / x["price"], 4),
              x["weekly"], x["carton"], x["launch_ready"], x["note"]) for x in cand_calc]
save_wb(os.path.join(ATT, "附件05_候选SKU池与上架准备.xlsx"), [(
    "候选SKU池", "候选SKU池与上架准备（首批试销深度按R-05）",
    ["候选SKU", "商品名称", "类目", "预设角色", "零售价CNY", "采购成本CNY", "毛利率", "预期周销量件", "箱规件/箱", "可上架日", "备注"],
    cand_rows, [14, 24, 12, 10, 12, 12, 10, 14, 11, 13, 34]
)])

# ---------- 交付物 ----------
matrix_rows = []
for x in calc:
    matrix_rows.append((x["code"], x["name"], x["cat"], x["role"], x["reason"], x["price"], x["cost"],
                        round(x["margin"], 4), x["weekly"], x["available"], x["aged_pct"] / 100,
                        x["target_inv"], x["shortage"], x["buy_qty"], x["hist_gmv"], x["hist_gp"]))
role_totals = []
for r in ROLES:
    xs = [x for x in calc if x["role"] == r]
    target_w = sum(WIDTH_MATRIX[c][r] for c in WIDTH_MATRIX)
    role_totals.append((r, len(xs), target_w, ssum(xs, "hist_gmv"), ssum(xs, "hist_gmv") / totals["hist_gmv"],
                        ssum(xs, "hist_gp"), ssum(xs, "hist_gp") / totals["hist_gp"],
                        ssum(xs, "target_inv"), ssum(xs, "target_inv") / totals["target_inv"] if totals["target_inv"] else 0,
                        ssum(xs, "buy_qty"), ssum(xs, "buy_cost")))
width_out_rows = []
for w in width_rows:
    width_out_rows.append((w["cat"], w["gmv_target"], w["benchmark"], w["calc_width"], w["active_total"],
                           w["matrix"]["引流"], w["active_counts"]["引流"], w["gaps"]["引流"],
                           w["matrix"]["利润"], w["active_counts"]["利润"], w["gaps"]["利润"],
                           w["matrix"]["形象"], w["active_counts"]["形象"], w["gaps"]["形象"],
                           w["matrix"]["清仓"], w["active_counts"]["清仓"], w["gaps"]["清仓"],
                           w["target_depth"], w["buy_qty"], w["buy_cost"]))
purchase_rows = []
for x in calc:
    if x["buy_qty"]:
        purchase_rows.append(("在售补货", x["code"], x["name"], x["cat"], x["role"], x["target_inv"], x["available"],
                              x["shortage"], x["carton"], x["moq"], x["buy_qty"], x["buy_cartons"], x["buy_cost"], x["buy_gp"], "缺口/MOQ/箱规取整"))
for x in selected:
    purchase_rows.append(("候选首批", x["code"], x["name"], x["cat"], x["role"], x["base_units"], 0,
                          x["base_units"], x["carton"], x["moq"], x["buy_qty"], x["buy_cartons"], x["buy_cost"], x["buy_gp"], "3周试销深度"))
purchase_rows.append(("合计", "", "", "", "", "", "", totals["shortage"] + ssum(selected, "base_units"), "", "",
                      totals["total_buy_qty"], totals["total_buy_cartons"], totals["total_buy_cost"], totals["total_buy_gp"], ""))
cand_out_rows = []
for x in cand_calc:
    matched = any(n == (x["cat"], x["role"]) for n in gap_needs)
    cand_out_rows.append((x["code"], x["name"], x["cat"], x["role"], "入选" if x["selected"] else "不入选",
                          x["base_units"], x["buy_qty"], x["buy_cartons"], x["buy_cost"], x["buy_gp"],
                          x["gmv_17w"], x["gp_17w"], x["note"] if matched or x["selected"] else "当前类目×角色无正缺口"))
check_rows = [
    ("当前可售库存", totals["available"], "件", "Σ在库+在途"),
    ("在售补货件数", totals["active_buy_qty"], "件", f"{sum(1 for x in calc if x['buy_qty'])}个SKU/{totals['active_buy_cartons']}箱"),
    ("候选首批件数", totals["candidate_buy_qty"], "件", f"{len(selected)}个SKU/{totals['candidate_buy_cartons']}箱"),
    ("计划期末占用仓容", totals["projected_inventory"], "件", "当前可售库存+全部采购件数"),
    ("仓容上限", WAREHOUSE_CAP, "件", "R-05"),
    ("仓容余量", WAREHOUSE_CAP - totals["projected_inventory"], "件", f"利用率{totals['capacity_util']:.1%}"),
    ("总采购成本", totals["total_buy_cost"], "CNY", "在售+候选"),
    ("采购预算上限", BUDGET_CAP, "CNY", "R-05"),
    ("预算余量", BUDGET_CAP - totals["total_buy_cost"], "CNY", f"预算利用率{totals['budget_util']:.1%}"),
    ("采购毛利潜力", totals["total_buy_gp"], "CNY", "Σ(零售价−采购成本)×采购件数"),
    ("采购毛利ROI", round(totals["purchase_roi"], 4), "倍", "采购毛利潜力÷总采购成本"),
]
boundary_rows = [
    ("清仓款不补货", "DP-CL05/FD-CL04/TY-CL04目标库存0，仍有在库3,350件并继续占仓"),
    ("恰好持平", "FM-IM03目标库存732件=可售库存732件，补货0"),
    ("超目标不补货", "FM-IM04/PC-LT03/TY-BK03/TR-CA02可售库存已超过目标库存"),
    ("MOQ上调", "DP-PC03缺口10→24件；FM-IM01缺口5→24件；FD-SN03缺口24→36件"),
    ("MOQ与箱规联合上调", "PC-BW01缺口15→48件；PC-CR02缺口13→48件；TY-PD02缺口1→48件"),
    ("高价不自动为形象", "TR-ST01零售价699元但无形象标记且非新品，销量排名超引流配额，判利润款"),
    ("候选干扰项", "CAND-FD06/CAND-TY06因类目×角色缺口不匹配不入选"),
]

deliv = os.path.join(DEL, "天猫旗舰店春夏品类角色矩阵与宽度深度规划.xlsx")
save_wb(deliv, [
    ("SKU角色矩阵", "SKU角色矩阵（24个在售SKU）", ["SKU", "商品名称", "类目", "角色", "判定依据", "零售价", "采购成本", "毛利率", "周均销量", "可售库存", "库龄占比", "目标库存", "补货缺口", "采购件数", "近8周GMV", "近8周毛利"], matrix_rows, [13, 23, 11, 8, 38, 10, 10, 9, 10, 10, 10, 10, 10, 10, 13, 13]),
    ("宽度深度矩阵", "类目×角色宽度深度矩阵", ["类目", "GMV目标", "单品基准", "目标宽度", "在售宽度", "目标引流", "在售引流", "引流缺口", "目标利润", "在售利润", "利润缺口", "目标形象", "在售形象", "形象缺口", "目标清仓", "在售清仓", "清仓缺口", "目标库存深度", "采购件数", "采购成本"], width_out_rows, [12, 13, 13, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 13, 10, 12]),
    ("角色贡献勾稽", "角色贡献度勾稽（近8周事实口径）", ["角色", "在售宽度", "目标宽度", "近8周GMV", "GMV占比", "近8周毛利", "毛利占比", "目标库存深度", "深度占比", "采购件数", "采购成本"], role_totals, [10, 10, 10, 14, 10, 14, 10, 13, 10, 10, 12]),
    ("采购补货计划", "在售补货+候选首批采购计划", ["类型", "SKU", "商品名称", "类目", "角色", "目标/基础件数", "可售库存", "缺口", "箱规", "MOQ", "采购件数", "箱数", "采购成本", "毛利潜力", "说明"], purchase_rows, [10, 13, 23, 11, 8, 13, 10, 9, 8, 8, 10, 8, 12, 12, 24]),
    ("候选SKU建议", "候选SKU补位建议", ["候选SKU", "商品名称", "类目", "预设角色", "结论", "首批基础件数", "首批采购件数", "箱数", "首批成本", "首批毛利潜力", "17周GMV参考", "17周毛利参考", "理由"], cand_out_rows, [14, 23, 11, 10, 8, 13, 13, 8, 12, 13, 13, 13, 34]),
    ("仓容预算校验", "仓容/预算/ROI闭环校验", ["指标", "数值", "单位", "口径"], check_rows, [24, 16, 10, 48]),
    ("口径与边界", "口径声明与边界案例", ["边界/口径", "处理"], boundary_rows, [24, 88]),
])

# ---------- stats ----------
stats = {
    "tid": "7709037514233646889",
    "baseline": str(BASE_DATE),
    "plan_weeks": PLAN_WEEKS,
    "active_sku_count": len(calc),
    "candidate_count": len(cand_calc),
    "selected_candidate_count": len(selected),
    "role_counts_active": {r: sum(1 for x in calc if x["role"] == r) for r in ROLES},
    "role_counts_target": {r: sum(WIDTH_MATRIX[c][r] for c in WIDTH_MATRIX) for r in ROLES},
    "width": {
        "target_total": totals["target_width"], "active_total": totals["active_width"], "gap_total": totals["width_gap"],
        "category": {w["cat"]: {"target": w["calc_width"], "active": w["active_total"], "gaps": w["gaps"]} for w in width_rows},
    },
    "contribution": {
        "hist_gmv_total": totals["hist_gmv"], "hist_gp_total": totals["hist_gp"],
        "role": {r: {
            "gmv": ssum([x for x in calc if x["role"] == r], "hist_gmv"),
            "gp": ssum([x for x in calc if x["role"] == r], "hist_gp"),
            "target_depth": ssum([x for x in calc if x["role"] == r], "target_inv"),
        } for r in ROLES},
    },
    "inventory": {
        "target_inv_total": totals["target_inv"], "available_total": totals["available"],
        "shortage_total": totals["shortage"], "projected_inventory": totals["projected_inventory"],
        "warehouse_cap": WAREHOUSE_CAP, "capacity_util": round(totals["capacity_util"], 6),
    },
    "purchase": {
        "active_rows": sum(1 for x in calc if x["buy_qty"]), "active_qty": totals["active_buy_qty"],
        "active_cartons": totals["active_buy_cartons"], "active_cost": totals["active_buy_cost"],
        "candidate_qty": totals["candidate_buy_qty"], "candidate_cartons": totals["candidate_buy_cartons"],
        "candidate_cost": totals["candidate_buy_cost"], "total_qty": totals["total_buy_qty"],
        "total_cartons": totals["total_buy_cartons"], "total_cost": totals["total_buy_cost"],
        "total_gp_potential": totals["total_buy_gp"], "roi": round(totals["purchase_roi"], 6),
        "budget_cap": BUDGET_CAP, "budget_util": round(totals["budget_util"], 6),
    },
    "candidate_selected": {x["code"]: {"category": x["cat"], "role": x["role"], "qty": x["buy_qty"], "cost": x["buy_cost"]} for x in selected},
    "candidate_17w": {"gmv": totals["candidate_gmv_17w"], "gp": totals["candidate_gp_17w"]},
    "sku_results": {x["code"]: {"role": x["role"], "target_inv": x["target_inv"], "available": x["available"], "shortage": x["shortage"], "buy_qty": x["buy_qty"], "buy_cost": x["buy_cost"]} for x in calc},
}
with open(os.path.join(_HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(json.dumps({
    "attachments": 5,
    "deliverable": os.path.basename(deliv),
    "target_width": totals["target_width"],
    "active_width": totals["active_width"],
    "width_gap": totals["width_gap"],
    "target_inv": totals["target_inv"],
    "active_purchase": [totals["active_buy_qty"], totals["active_buy_cartons"], totals["active_buy_cost"]],
    "candidate_purchase": [totals["candidate_buy_qty"], totals["candidate_buy_cartons"], totals["candidate_buy_cost"]],
    "total_purchase": [totals["total_buy_qty"], totals["total_buy_cartons"], totals["total_buy_cost"]],
    "projected_inventory": totals["projected_inventory"],
    "capacity_util": round(totals["capacity_util"] * 100, 1),
    "budget_util": round(totals["budget_util"] * 100, 1),
    "roi": round(totals["purchase_roi"] * 100, 1),
}, ensure_ascii=False))
