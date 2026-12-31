#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037405281914678 直播策划与排品工作流 > 分析直播历史数据（P2，meta_hit=false）

场景：棉朵BloomBaby 双11周期（2025-10-25~2025-11-11）14场抖音/TikTok直播复盘，
为 2025-11-28 黑五排品、时段、主播组合与投流预算提供依据。复盘基准日 2025-11-16，
退货快照截至 2025-11-15 24:00。

产出：attachments/ 5 份输入 xlsx + deliverables/ 1 份 GT xlsx（真实公式 + OOXML 缓存）
+ tmp/stats.json。所有关键数字由本脚本从附件同源数据实算。
"""
import io
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP, getcontext

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

getcontext().prec = 28

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

TID = "7709037405281914678"
BRAND = "棉朵BloomBaby"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = os.path.join(PKG, "tmp")
for _d in (ATT, DEL, TMP):
    os.makedirs(_d, exist_ok=True)

BASE_DATE = date(2025, 11, 16)
RETURN_SNAPSHOT = "2025-11-15 24:00"
BLACK_FRIDAY = "2025-11-28"
MONEY2 = "0.00"
PCT6 = "0.000000%"
NUM6 = "0.000000"
INT = "#,##0"
SECT_FONT = Font(bold=True, size=11)


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(D("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(D("0.000001"), rounding=ROUND_HALF_UP)


def xval(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def write_sheet(ws, headers, data, widths, title, notes=None, fmts=None):
    r = 1
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            cell = ws.cell(r, j, xval(v))
            if fmts and j in fmts:
                cell.number_format = fmts[j]
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    return hr


def allocate_orders(total, weights):
    keys = list(weights.keys())
    raw = {k: D(total) * D(weights[k]) for k in keys}
    base = {k: int(raw[k]) for k in keys}
    rem = total - sum(base.values())
    order = sorted(keys, key=lambda k: (raw[k] - base[k], -keys.index(k)), reverse=True)
    for k in order[:rem]:
        base[k] += 1
    return base


def allocate_count_list(total, weights):
    s = D(sum(weights))
    raw = [D(total) * D(w) / s for w in weights]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base


def allocate_money(total, weights):
    total = q2(total)
    s = D(sum(weights))
    out = []
    acc = D("0.00")
    for i, w in enumerate(weights):
        if i == len(weights) - 1:
            v = total - acc
        else:
            v = q2(total * D(w) / s)
            acc += v
        out.append(v)
    return out


# ============================================================
# 1) 业务常量与 14 场直播设计
# ============================================================
PRODUCTS = {
    "DB-NB52": dict(name="云柔纸尿裤NB52×2包", category="纸尿裤", price=D("112.00"), unit_mult=D("1.15")),
    "DB-L38": dict(name="云柔拉拉裤L38×2包", category="纸尿裤", price=D("122.00"), unit_mult=D("1.12")),
    "FW-80": dict(name="柔护湿巾80抽×3包", category="纸品消耗", price=D("42.00"), unit_mult=D("1.65")),
    "BC-100": dict(name="婴儿棉柔巾100抽×6包", category="纸品消耗", price=D("61.00"), unit_mult=D("1.30")),
    "SN-R225": dict(name="有机米粉225g×2罐", category="婴幼儿辅食", price=D("72.00"), unit_mult=D("1.20")),
    "SN-P6": dict(name="果蔬泥混合6袋", category="婴幼儿辅食", price=D("91.00"), unit_mult=D("1.35")),
    "TH-01": dict(name="恒温辅食碗", category="喂养耐用品", price=D("132.00"), unit_mult=D("1.00")),
}
PRODUCT_ORDER = list(PRODUCTS.keys())

ORDER_WEIGHTS = {
    "A": {"DB-NB52": D("0.25"), "DB-L38": D("0.21"), "FW-80": D("0.15"), "BC-100": D("0.09"), "SN-R225": D("0.10"), "SN-P6": D("0.11"), "TH-01": D("0.09")},
    "B": {"DB-NB52": D("0.21"), "DB-L38": D("0.21"), "FW-80": D("0.20"), "BC-100": D("0.10"), "SN-R225": D("0.10"), "SN-P6": D("0.13"), "TH-01": D("0.05")},
    "C": {"DB-NB52": D("0.22"), "DB-L38": D("0.18"), "FW-80": D("0.13"), "BC-100": D("0.08"), "SN-R225": D("0.10"), "SN-P6": D("0.23"), "TH-01": D("0.06")},
    "D": {"DB-NB52": D("0.24"), "DB-L38": D("0.23"), "FW-80": D("0.14"), "BC-100": D("0.10"), "SN-R225": D("0.11"), "SN-P6": D("0.12"), "TH-01": D("0.06")},
}

SEQUENCE_PATTERNS = {
    "A": [("DB-NB52", 16), ("FW-80", 9), ("DB-L38", 16), ("SN-R225", 10), ("BC-100", 9), ("SN-P6", 12), ("TH-01", 8), ("DB-NB52", 12), ("FW-80", 6)],
    "B": [("FW-80", 10), ("DB-NB52", 15), ("SN-P6", 14), ("DB-L38", 16), ("BC-100", 8), ("SN-R225", 10), ("TH-01", 8), ("DB-L38", 10), ("FW-80", 6)],
    "C": [("SN-P6", 20), ("SN-R225", 10), ("DB-NB52", 16), ("FW-80", 9), ("DB-L38", 16), ("BC-100", 8), ("TH-01", 8), ("DB-NB52", 10), ("SN-P6", 8)],
    "D": [("DB-L38", 16), ("DB-NB52", 15), ("FW-80", 9), ("SN-R225", 10), ("SN-P6", 12), ("BC-100", 8), ("TH-01", 8), ("DB-L38", 10), ("FW-80", 6)],
}

DEMAND_INDEX = {
    "2025-10-25": D("0.92"), "2025-10-26": D("0.94"), "2025-10-27": D("0.95"),
    "2025-10-28": D("0.96"), "2025-10-29": D("0.97"), "2025-10-30": D("0.98"),
    "2025-10-31": D("1.00"), "2025-11-01": D("1.03"), "2025-11-02": D("1.04"),
    "2025-11-03": D("1.06"), "2025-11-04": D("1.07"), "2025-11-05": D("1.09"),
    "2025-11-06": D("1.12"), "2025-11-07": D("1.15"), "2025-11-08": D("1.18"),
    "2025-11-09": D("1.21"), "2025-11-10": D("1.24"), "2025-11-11": D("1.32"),
}

RETURN_MATURITY = {
    0: D("0.12"), 1: D("0.25"), 2: D("0.38"), 3: D("0.50"), 4: D("0.61"),
    5: D("0.70"), 6: D("0.76"), 7: D("0.82"), 8: D("0.87"), 9: D("0.91"),
    10: D("0.94"), 11: D("0.96"), 12: D("0.97"), 13: D("0.98"), 14: D("1.00"),
}

FINAL_RETURN_RATE = {
    "L01": D("0.092"), "L02": D("0.086"), "L03": D("0.105"), "L04": D("0.082"),
    "L05": D("0.094"), "L06": D("0.088"), "L07": D("0.097"), "L08": D("0.084"),
    "L09": D("0.112"), "L10": D("0.128"), "L11": D("0.103"), "L12": D("0.145"),
    "L13": D("0.122"), "L14": D("0.158"),
}

SESSION_DEFS = [
    dict(id="L01", date="2025-10-25", platform="抖音", slot="晚高峰", start="19:30", end="22:00", minutes=150, host="林潇然", pattern="A", natural_uv=5200, paid_uv=1500, natural_orders=196, paid_orders=45, target_roas=D("3.4")),
    dict(id="L02", date="2025-10-26", platform="抖音", slot="下午场", start="14:00", end="16:30", minutes=150, host="周雨眠", pattern="B", natural_uv=4700, paid_uv=1000, natural_orders=181, paid_orders=31, target_roas=D("3.1")),
    dict(id="L03", date="2025-10-28", platform="TikTok", slot="晚高峰", start="20:00", end="22:30", minutes=150, host="陈以宁", pattern="C", natural_uv=5000, paid_uv=2200, natural_orders=179, paid_orders=57, target_roas=D("2.5")),
    dict(id="L04", date="2025-10-29", platform="抖音", slot="早间场", start="10:00", end="12:00", minutes=120, host="赵望舒", pattern="B", natural_uv=3800, paid_uv=800, natural_orders=103, paid_orders=19, target_roas=D("2.7")),
    dict(id="L05", date="2025-10-30", platform="TikTok", slot="晚高峰", start="20:00", end="22:30", minutes=150, host="林潇然", pattern="A", natural_uv=5600, paid_uv=1800, natural_orders=216, paid_orders=52, target_roas=D("3.3")),
    dict(id="L06", date="2025-11-01", platform="抖音", slot="晚高峰", start="19:30", end="22:00", minutes=150, host="周雨眠", pattern="A", natural_uv=6500, paid_uv=1500, natural_orders=313, paid_orders=51, target_roas=D("3.6")),
    dict(id="L07", date="2025-11-02", platform="TikTok", slot="下午场", start="14:00", end="16:30", minutes=150, host="陈以宁", pattern="D", natural_uv=5200, paid_uv=1300, natural_orders=177, paid_orders=35, target_roas=D("3.0")),
    dict(id="L08", date="2025-11-04", platform="抖音", slot="早间场", start="10:00", end="12:00", minutes=120, host="林潇然", pattern="B", natural_uv=4300, paid_uv=900, natural_orders=149, paid_orders=23, target_roas=D("3.2")),
    dict(id="L09", date="2025-11-05", platform="TikTok", slot="晚高峰", start="20:00", end="22:30", minutes=150, host="周雨眠", pattern="C", natural_uv=7200, paid_uv=3600, natural_orders=352, paid_orders=104, target_roas=D("2.6")),
    dict(id="L10", date="2025-11-07", platform="抖音", slot="晚高峰", start="19:30", end="22:00", minutes=150, host="陈以宁", pattern="A", natural_uv=7600, paid_uv=6500, natural_orders=339, paid_orders=163, target_roas=D("2.1")),
    dict(id="L11", date="2025-11-08", platform="TikTok", slot="下午场", start="14:00", end="16:30", minutes=150, host="林潇然", pattern="D", natural_uv=6800, paid_uv=2400, natural_orders=277, paid_orders=72, target_roas=D("2.7")),
    dict(id="L12", date="2025-11-09", platform="抖音", slot="晚高峰", start="19:30", end="22:00", minutes=150, host="赵望舒", pattern="B", natural_uv=8200, paid_uv=6100, natural_orders=351, paid_orders=140, target_roas=D("2.0")),
    dict(id="L13", date="2025-11-10", platform="TikTok", slot="晚高峰", start="20:00", end="22:30", minutes=150, host="陈以宁", pattern="C", natural_uv=7900, paid_uv=4500, natural_orders=365, paid_orders=117, target_roas=D("2.4")),
    dict(id="L14", date="2025-11-11", platform="抖音", slot="晚高峰", start="19:30", end="23:00", minutes=210, host="周雨眠", pattern="C", natural_uv=10800, paid_uv=7800, natural_orders=666, paid_orders=218, target_roas=D("2.2")),
]

EVENTS = {
    "L01": "无异常；常规纸尿裤开场",
    "L02": "无异常；湿巾开场测试",
    "L03": "TikTok短视频预热素材于开播前2小时上线",
    "L04": "开播前10分钟直播间推流抖动，平台未判事故",
    "L05": "无异常；纸尿裤开场",
    "L06": "无异常；会员券常规发放",
    "L07": "辅食碗库存可售量较低但未售罄",
    "L08": "SN-R225在11:05~11:25局部仓缺货，主播改推BC-100",
    "L09": "开播30分钟后追加一轮信息流投放",
    "L10": "20:50追加投流；平台同步发放类目券",
    "L11": "无异常；下午场自然流量占比稳定",
    "L12": "平台券与店铺券叠加；21:10追加投流",
    "L13": "TikTok大促主会场资源位曝光",
    "L14": "大促收官场延长至23:00；20:30与22:00两轮追加投流",
}

HOSTS = [
    ["林潇然", "主播", "4年", "抖音/TikTok", "纸尿裤与纸品消耗", "每周最多5场；黑五可排11-27/11-28"],
    ["周雨眠", "主播", "5年", "抖音/TikTok", "纸尿裤、辅食组合讲解", "每周最多4场；可覆盖晚高峰"],
    ["陈以宁", "主播", "3年", "抖音/TikTok", "英文辅食与喂养场景讲解", "每周最多4场；可播TikTok英文场"],
    ["赵望舒", "主播", "2年", "抖音", "纸品消耗与母婴耐用品", "每周最多3场；黑五可排11-27/11-28"],
    ["许知夏", "副播", "2年", "抖音/TikTok", "评论区答疑与尺码引导", "黑五全档可排"],
    ["顾明澈", "副播", "3年", "TikTok", "英文答疑与跨境物流说明", "黑五全档可排"],
]


def build_dataset():
    sessions = []
    segments = []
    pair_rows = []
    paid_windows = []
    natural_entries = []
    pair_order_counts = {
        "L01": 8, "L02": 3, "L03": 8, "L04": 2, "L05": 9, "L06": 13, "L07": 7,
        "L08": 3, "L09": 14, "L10": 18, "L11": 11, "L12": 7, "L13": 15, "L14": 28,
    }

    for sidx, sd in enumerate(SESSION_DEFS):
        total_orders = sd["natural_orders"] + sd["paid_orders"]
        product_orders = allocate_orders(total_orders, ORDER_WEIGHTS[sd["pattern"]])
        product_gmv = {sku: q2(PRODUCTS[sku]["price"] * product_orders[sku]) for sku in PRODUCT_ORDER}
        gmv = sum(product_gmv.values(), D("0.00"))
        factor = D("1.10")
        paid_gmv = q2(gmv * (D(sd["paid_orders"]) * factor) / (D(sd["paid_orders"]) * factor + D(sd["natural_orders"])))
        natural_gmv = gmv - paid_gmv
        spend = q2(paid_gmv / sd["target_roas"])
        y, m, dd = map(int, sd["date"].split("-"))
        end_date = date(y, m, dd)
        age = (BASE_DATE - end_date).days
        maturity = RETURN_MATURITY[min(age, 14)]
        final_ret = q2(gmv * FINAL_RETURN_RATE[sd["id"]])
        obs_ret = q2(final_ret * maturity)
        proj_ret = q2(obs_ret / maturity)
        obs_ret_orders = max(1, int((D(total_orders) * FINAL_RETURN_RATE[sd["id"]] * maturity * D("0.80")).quantize(D("1"), rounding=ROUND_HALF_UP)))
        total_uv = sd["natural_uv"] + sd["paid_uv"]
        s = dict(sd)
        s.update(
            end_date=end_date, total_uv=total_uv, total_orders=total_orders,
            product_orders=product_orders, product_gmv=product_gmv, gmv=gmv,
            natural_gmv=natural_gmv, paid_gmv=paid_gmv, spend=spend,
            demand_index=DEMAND_INDEX[sd["date"]], age_days=age, maturity=maturity,
            observed_return_gmv=obs_ret, observed_return_orders=obs_ret_orders,
            projected_return_gmv=proj_ret,
        )
        s["cvr"] = D(total_orders) / D(total_uv)
        s["aov"] = gmv / D(total_orders)
        s["paid_uv_share"] = D(sd["paid_uv"]) / D(total_uv)
        s["natural_cvr"] = D(sd["natural_orders"]) / D(sd["natural_uv"])
        s["paid_cvr"] = D(sd["paid_orders"]) / D(sd["paid_uv"])
        s["paid_roas"] = paid_gmv / spend
        s["natural_gmv_share"] = natural_gmv / gmv
        s["observed_return_rate"] = obs_ret / gmv
        s["projected_return_rate"] = proj_ret / gmv
        s["adjusted_net_gmv"] = gmv - proj_ret
        s["norm_natural_cvr"] = s["natural_cvr"] / s["demand_index"]
        s["quality_index"] = s["adjusted_net_gmv"] / D(total_uv) / s["demand_index"] * D("1000")
        if s["paid_uv_share"] >= D("0.35") and s["paid_roas"] < D("2.80"):
            traffic_class = "高依赖"
        elif s["paid_uv_share"] >= D("0.30") or s["paid_roas"] < D("2.80"):
            traffic_class = "关注"
        else:
            traffic_class = "均衡"
        s["traffic_class"] = traffic_class
        sessions.append(s)

        # 商品分时证据：同 SKU 多段出现时，按分钟占比拆分订单与GMV。
        pattern = SEQUENCE_PATTERNS[sd["pattern"]]
        minute_cursor = 7 if sd["minutes"] <= 120 else 8
        occurrence = []
        for seq, (sku, mins) in enumerate(pattern, 1):
            occurrence.append(dict(seq=seq, sku=sku, mins=mins, start=minute_cursor, end=minute_cursor + mins))
            minute_cursor += mins + 2
        per_sku_occ = defaultdict(list)
        for occ in occurrence:
            per_sku_occ[occ["sku"]].append(occ)
        sku_segment_values = {}
        for sku, occs in per_sku_occ.items():
            minutes = [o["mins"] for o in occs]
            order_parts = allocate_count_list(product_orders[sku], minutes)
            gmv_parts = allocate_money(product_gmv[sku], minutes)
            sku_segment_values[sku] = list(zip(occs, order_parts, gmv_parts))
        for sku, parts in sku_segment_values.items():
            for occ, orders_part, gmv_part in parts:
                units = int((D(orders_part) * PRODUCTS[sku]["unit_mult"]).quantize(D("1"), rounding=ROUND_HALF_UP))
                units = max(orders_part, units)
                adj_part = gmv_part * s["natural_gmv_share"] / s["demand_index"]
                segments.append(dict(
                    session=sd["id"], segment_id=f"{sd['id']}-S{occ['seq']:02d}", seq=occ["seq"],
                    start=occ["start"], end=occ["end"], minutes=occ["mins"], sku=sku,
                    name=PRODUCTS[sku]["name"], category=PRODUCTS[sku]["category"],
                    orders=orders_part, units=units, gmv=gmv_part,
                    natural_gmv_share=s["natural_gmv_share"], demand_index=s["demand_index"],
                    adjusted_gmv=adj_part,
                ))

        # 连带订单原始计数。pair_orders 只作为平台订单明细聚合事实输入。
        first_db = next(o for o in occurrence if o["sku"] == "DB-NB52")
        first_fw = next(o for o in occurrence if o["sku"] == "FW-80")
        anchor_orders = product_orders["DB-NB52"]
        pair_orders = pair_order_counts[sd["id"]]
        pair_rows.append(dict(
            session=sd["id"], anchor="DB-NB52", companion="FW-80",
            anchor_orders=anchor_orders, pair_orders=pair_orders, total_orders=total_orders,
            anchor_first_seq=first_db["seq"], companion_first_seq=first_fw["seq"],
            minute_gap=first_fw["start"] - first_db["start"],
            group=("纸尿裤先讲" if first_db["seq"] < first_fw["seq"] and first_fw["start"] - first_db["start"] <= 45 else "反向或对照"),
        ))

        # 分时投流明细：按实际场次时长覆盖120/150/210分钟，合计严格等于场次值。
        if sd["minutes"] <= 120:
            weights_uv = [20, 28, 30, 22]
        elif sd["minutes"] <= 150:
            weights_uv = [15, 20, 25, 22, 18]
        else:
            weights_uv = [12, 15, 17, 16, 15, 14, 11]
        pv_variations = {
            4: [[2, -1, 0, -1], [-2, 1, 1, -1], [1, -2, 0, 1], [0, 1, -2, 1]],
            5: [[2, -1, 1, -1, -1], [-2, 1, 0, 1, 0], [1, 0, -2, 1, 0], [0, 1, -1, -1, 1]],
            7: [[2, -1, 1, 0, -1, -1, 0], [-2, 1, 0, 1, 0, -1, 1], [1, 0, -2, 1, 0, 1, -1], [0, 1, -1, -1, 1, 0, 0]],
        }
        pv = pv_variations[len(weights_uv)][sidx % len(pv_variations[len(weights_uv)])]
        weights_uv = [w + dv for w, dv in zip(weights_uv, pv)]
        uv_parts = allocate_count_list(sd["paid_uv"], weights_uv)
        spend_parts = allocate_money(spend, weights_uv)
        for i, (uvp, spp) in enumerate(zip(uv_parts, spend_parts), 1):
            paid_windows.append(dict(
                session=sd["id"], window=f"W{i}", start=(i - 1) * 30, end=min(sd["minutes"], i * 30),
                paid_uv=uvp, spend=spp, impressions=uvp * (17 + i),
                clicks=int((D(uvp) * D("1.18")).quantize(D("1"), rounding=ROUND_HALF_UP)),
            ))

        # 自然流量入口拆分。
        if sd["platform"] == "TikTok":
            nw_base = [36, 31, 19, 14]
        else:
            nw_base = [39, 34, 15, 12]
        nw_variations = [
            [2, -1, 0, -1], [-2, 1, 1, -1], [1, -2, 0, 1],
            [0, 1, -2, 1], [-1, 0, 2, -1], [1, 0, -1, 0],
        ]
        nv = nw_variations[sidx % len(nw_variations)]
        nw = [w + dv for w, dv in zip(nw_base, nv)]
        nparts = allocate_count_list(sd["natural_uv"], nw)
        for channel, uvpart in zip(["短视频引流", "推荐feed", "搜索", "粉丝/关注页"], nparts):
            natural_entries.append(dict(session=sd["id"], channel=channel, uv=uvpart))

    return sessions, segments, pair_rows, paid_windows, natural_entries


SESSIONS, SEGMENTS, PAIR_ROWS, PAID_WINDOWS, NATURAL_ENTRIES = build_dataset()
SMAP = {s["id"]: s for s in SESSIONS}


def aggregate_product():
    out = {}
    for sku in PRODUCT_ORDER:
        rows = [r for r in SEGMENTS if r["sku"] == sku]
        orders = sum(r["orders"] for r in rows)
        gmv = sum((r["gmv"] for r in rows), D("0.00"))
        minutes = sum(r["minutes"] for r in rows)
        adj = sum((r["adjusted_gmv"] for r in rows), D("0.00"))
        out[sku] = dict(orders=orders, gmv=gmv, minutes=minutes, adjusted_gmv=adj,
                        raw_pm=(gmv / D(minutes) if minutes else D("0")),
                        adjusted_pm=(adj / D(minutes) if minutes else D("0")))
    return out


def pair_summary():
    after = [r for r in PAIR_ROWS if r["group"] == "纸尿裤先讲"]
    ctrl = [r for r in PAIR_ROWS if r["group"] != "纸尿裤先讲"]
    a_anchor = sum(r["anchor_orders"] for r in after)
    a_pair = sum(r["pair_orders"] for r in after)
    c_anchor = sum(r["anchor_orders"] for r in ctrl)
    c_pair = sum(r["pair_orders"] for r in ctrl)
    ar = D(a_pair) / D(a_anchor)
    cr = D(c_pair) / D(c_anchor)
    diff = ar - cr
    total_anchor = sum(r["anchor_orders"] for r in PAIR_ROWS)
    opportunity_orders = diff * D(total_anchor)
    opportunity_gmv = q2(opportunity_orders * D("39.60"))
    return dict(after_anchor=a_anchor, after_pair=a_pair, control_anchor=c_anchor, control_pair=c_pair,
                after_rate=ar, control_rate=cr, diff=diff, total_anchor=total_anchor,
                opportunity_orders=opportunity_orders, opportunity_gmv=opportunity_gmv)


PRODUCT_AGG = aggregate_product()
PAIR_SUMMARY = pair_summary()


def weighted_norm(ids):
    num = sum(D(SMAP[sid]["natural_uv"]) * SMAP[sid]["norm_natural_cvr"] for sid in ids)
    den = sum(D(SMAP[sid]["natural_uv"]) for sid in ids)
    return num / den


TIME_CONTRASTS = [
    dict(host="林潇然", platform="TikTok", evening=["L05"], afternoon=["L11"],
         evening_value=weighted_norm(["L05"]), afternoon_value=weighted_norm(["L11"])),
    dict(host="陈以宁", platform="TikTok", evening=["L03", "L13"], afternoon=["L07"],
         evening_value=weighted_norm(["L03", "L13"]), afternoon_value=weighted_norm(["L07"])),
    dict(host="周雨眠", platform="抖音", evening=["L06", "L14"], afternoon=["L02"],
         evening_value=weighted_norm(["L06", "L14"]), afternoon_value=weighted_norm(["L02"])),
]
for tc in TIME_CONTRASTS:
    tc["uplift"] = tc["evening_value"] / tc["afternoon_value"] - D("1")

HOST_COMPARISON = [
    dict(host="周雨眠", sessions=["L06", "L14"], value=weighted_norm(["L06", "L14"]), evidence="中等证据：两场均为晚高峰，但L14高投流且为大促收官场"),
    dict(host="林潇然", sessions=["L01"], value=weighted_norm(["L01"]), evidence="弱证据：单场低投流晚高峰"),
    dict(host="陈以宁", sessions=["L10"], value=weighted_norm(["L10"]), evidence="弱证据：单场且高投流"),
    dict(host="赵望舒", sessions=["L12"], value=weighted_norm(["L12"]), evidence="弱证据：单场且高投流，不能绝对化"),
]

for _hc in HOST_COMPARISON:
    _hc["zhou_uplift"] = HOST_COMPARISON[0]["value"] / _hc["value"] - D("1")


def totals():
    return dict(
        sessions=len(SESSIONS),
        uv=sum(s["total_uv"] for s in SESSIONS),
        natural_uv=sum(s["natural_uv"] for s in SESSIONS),
        paid_uv=sum(s["paid_uv"] for s in SESSIONS),
        orders=sum(s["total_orders"] for s in SESSIONS),
        natural_orders=sum(s["natural_orders"] for s in SESSIONS),
        paid_orders=sum(s["paid_orders"] for s in SESSIONS),
        gmv=sum((s["gmv"] for s in SESSIONS), D("0.00")),
        natural_gmv=sum((s["natural_gmv"] for s in SESSIONS), D("0.00")),
        paid_gmv=sum((s["paid_gmv"] for s in SESSIONS), D("0.00")),
        spend=sum((s["spend"] for s in SESSIONS), D("0.00")),
        observed_return=sum((s["observed_return_gmv"] for s in SESSIONS), D("0.00")),
        projected_return=sum((s["projected_return_gmv"] for s in SESSIONS), D("0.00")),
        adjusted_net=sum((s["adjusted_net_gmv"] for s in SESSIONS), D("0.00")),
    )


TOTALS = totals()
TOTALS["blended_cvr"] = D(TOTALS["orders"]) / D(TOTALS["uv"])
TOTALS["natural_cvr"] = D(TOTALS["natural_orders"]) / D(TOTALS["natural_uv"])
TOTALS["paid_cvr"] = D(TOTALS["paid_orders"]) / D(TOTALS["paid_uv"])
TOTALS["roas"] = TOTALS["paid_gmv"] / TOTALS["spend"]
TOTALS["observed_return_rate"] = TOTALS["observed_return"] / TOTALS["gmv"]
TOTALS["projected_return_rate"] = TOTALS["projected_return"] / TOTALS["gmv"]
TOTALS["return_uplift_pp"] = TOTALS["projected_return_rate"] - TOTALS["observed_return_rate"]

# ============================================================
# 2) 输入附件
# ============================================================
def write_attachment01():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "场次总览"
    rows = []
    for s in SESSIONS:
        rows.append([
            s["id"], s["date"], s["platform"], s["slot"], s["start"], s["end"], s["minutes"], s["host"],
            s["total_uv"], s["total_orders"], q2(s["gmv"]), q6(s["cvr"]), q2(s["aov"]),
            f"自然UV {s['natural_uv']} / 付费UV {s['paid_uv']}", EVENTS[s["id"]],
        ])
    write_sheet(
        ws,
        ["场次ID", "日期", "平台", "时段", "开始", "结束", "时长(分钟)", "主播", "总UV", "总订单", "GMV(US$)", "平台转化率", "客单价(US$)", "流量结构原始值", "大促执行事件"],
        rows,
        [10, 12, 10, 10, 9, 9, 12, 10, 10, 10, 14, 12, 13, 28, 56],
        f"{BRAND} · 双11周期14场直播场次级原始数据（2025-10-25~2025-11-11）",
        notes=["说明：金额为财务统一折算后的US$；平台转化率与客单价为平台场次快照字段，付费/自然拆分明细见附件04。"],
        fmts={11: MONEY2, 12: PCT6, 13: MONEY2},
    )
    ws2 = wb.create_sheet("退货快照")
    rows2 = []
    for s in SESSIONS:
        rows2.append([s["id"], s["date"], s["end"], s["age_days"], RETURN_SNAPSHOT, s["observed_return_orders"], q2(s["observed_return_gmv"])])
    write_sheet(
        ws2,
        ["场次ID", "场次日期", "结束时间", "距基准日天数", "退货快照截止", "已观察到退货订单", "已观察退货GMV(US$)"],
        rows2,
        [10, 12, 10, 14, 20, 16, 20],
        f"{BRAND} · 退货观察快照（截至{RETURN_SNAPSHOT}）",
        notes=["说明：本表只记录已观察退货事实，不预填成熟后估计值；成熟进度曲线见附件05。"],
        fmts={7: MONEY2},
    )
    wb.save(os.path.join(ATT, "附件01_直播场次级原始数据.xlsx"))


def write_attachment02():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "商品分时成交明细"
    rows = []
    for r in SEGMENTS:
        rows.append([r["session"], r["segment_id"], r["seq"], r["start"], r["end"], r["minutes"], r["sku"], r["name"], r["category"], r["orders"], r["units"], q2(r["gmv"])])
    write_sheet(
        ws,
        ["场次ID", "分段ID", "排品顺序", "开始分钟", "结束分钟", "讲解分钟", "SKU", "商品名称", "类目", "归因订单", "销售units", "归因GMV(US$)"],
        rows,
        [10, 12, 10, 10, 10, 10, 12, 26, 14, 10, 10, 16],
        f"{BRAND} · 商品级分时成交明细（126条平台归因分段）",
        notes=["说明：归因GMV为平台按最后讲解归因到分段的订单GMV；同一订单的跨品连带需结合连带订单汇总表分析。"],
        fmts={12: MONEY2},
    )
    ws2 = wb.create_sheet("商品主数据")
    rows2 = []
    for sku in PRODUCT_ORDER:
        p = PRODUCTS[sku]
        rows2.append([sku, p["name"], p["category"], q2(p["price"]), "黑五可售", "常规母婴类目"])
    write_sheet(
        ws2,
        ["SKU", "商品名称", "类目", "标准组合价(US$)", "黑五库存状态", "类目属性"],
        rows2,
        [12, 28, 14, 18, 14, 18],
        f"{BRAND} · 直播商品主数据",
        fmts={4: MONEY2},
    )
    ws3 = wb.create_sheet("连带订单原始汇总")
    rows3 = []
    for r in PAIR_ROWS:
        rows3.append([r["session"], r["anchor"], r["companion"], r["anchor_orders"], r["pair_orders"], r["total_orders"], r["anchor_first_seq"], r["companion_first_seq"], r["minute_gap"]])
    write_sheet(
        ws3,
        ["场次ID", "锚定SKU", "连带SKU", "锚定SKU订单数", "同单含连带SKU订单数", "场次总订单", "锚定SKU首次顺序", "连带SKU首次顺序", "连带SKU开始分钟-锚定SKU开始分钟"],
        rows3,
        [10, 12, 12, 16, 22, 12, 16, 16, 30],
        f"{BRAND} · DB-NB52与FW-80同单连带原始计数",
        notes=["说明：本表只给订单包含关系与首次讲解位置，不预设因果或优劣标签。"],
    )
    wb.save(os.path.join(ATT, "附件02_商品分时成交明细.xlsx"))


def write_attachment03():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "主播名册"
    write_sheet(
        ws,
        ["主播/副播", "角色", "直播经验", "可播平台", "熟悉类目", "黑五排班约束"],
        HOSTS,
        [12, 8, 10, 16, 30, 46],
        f"{BRAND} · 主播与副播名册（中性事实）",
    )
    ws2 = wb.create_sheet("场次排班映射")
    rows = []
    for i, s in enumerate(SESSIONS):
        assistant = "顾明澈" if s["platform"] == "TikTok" else "许知夏"
        host_ratio = [D("0.78"), D("0.76"), D("0.80"), D("0.77"), D("0.79"), D("0.75"), D("0.81")][i % 7]
        host_minutes = int((D(s["minutes"]) * host_ratio).quantize(D("1"), rounding=ROUND_HALF_UP))
        rows.append([s["id"], s["date"], s["platform"], s["slot"], s["host"], assistant, host_minutes, s["minutes"] - host_minutes, "主播未跨场连播"])
    write_sheet(
        ws2,
        ["场次ID", "日期", "平台", "时段", "主播", "副播", "主播讲解分钟", "副播/互动分钟", "排班备注"],
        rows,
        [10, 12, 10, 10, 10, 10, 14, 14, 26],
        f"{BRAND} · 14场直播主播排班映射",
    )
    ws3 = wb.create_sheet("黑五可排班约束")
    rows3 = [
        ["2025-11-27", "林潇然", "可排2场", "不得连续超过3小时"],
        ["2025-11-28", "林潇然", "可排2场", "可覆盖晚高峰"],
        ["2025-11-27", "周雨眠", "可排1场", "单日直播不超过3小时"],
        ["2025-11-28", "周雨眠", "可排2场", "两场间隔至少4小时"],
        ["2025-11-27", "陈以宁", "可排2场", "具备英文直播能力"],
        ["2025-11-28", "陈以宁", "可排2场", "具备英文直播能力"],
        ["2025-11-27", "赵望舒", "可排1场", "须配许知夏副播"],
        ["2025-11-28", "赵望舒", "可排1场", "须配许知夏副播"],
    ]
    write_sheet(
        ws3,
        ["日期", "主播", "可排场次", "约束"],
        rows3,
        [12, 10, 12, 36],
        f"{BRAND} · 黑五主播排班约束",
    )
    wb.save(os.path.join(ATT, "附件03_主播排班与场次映射.xlsx"))


def write_attachment04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "场次流量归因"
    rows = []
    for s in SESSIONS:
        rows.append([s["id"], s["natural_uv"], s["paid_uv"], s["natural_orders"], s["paid_orders"], q2(s["natural_gmv"]), q2(s["paid_gmv"]), q2(s["spend"])])
    write_sheet(
        ws,
        ["场次ID", "自然UV", "付费UV", "自然订单", "付费订单", "自然GMV(US$)", "付费GMV(US$)", "投流消耗(US$)"],
        rows,
        [10, 10, 10, 10, 10, 16, 16, 16],
        f"{BRAND} · 场次级自然/付费流量与消耗原始拆分",
        notes=["说明：本表仅记录渠道拆分事实，不预计算ROAS或优劣标签。"],
        fmts={6: MONEY2, 7: MONEY2, 8: MONEY2},
    )
    ws2 = wb.create_sheet("分时投流明细")
    rows2 = []
    for r in PAID_WINDOWS:
        rows2.append([r["session"], r["window"], r["start"], r["end"], r["paid_uv"], q2(r["spend"]), r["impressions"], r["clicks"]])
    write_sheet(
        ws2,
        ["场次ID", "窗口", "开始分钟", "结束分钟", "付费UV", "消耗(US$)", "曝光", "点击"],
        rows2,
        [10, 8, 10, 10, 10, 12, 12, 10],
        f"{BRAND} · 30分钟粒度投流消耗明细（70行）",
        fmts={6: MONEY2},
    )
    ws3 = wb.create_sheet("自然流量入口拆分")
    rows3 = [[r["session"], r["channel"], r["uv"]] for r in NATURAL_ENTRIES]
    write_sheet(
        ws3,
        ["场次ID", "自然流量入口", "UV"],
        rows3,
        [10, 18, 10],
        f"{BRAND} · 自然流量入口原始拆分（56行）",
    )
    wb.save(os.path.join(ATT, "附件04_投流消耗与自然流量明细.xlsx"))


def write_attachment05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分析口径规则"
    rules = [
        ["LA-01", "范围与时间基准", "分析范围为2025-10-25~2025-11-11共14场直播；复盘基准日为2025-11-16；退货快照截至2025-11-15 24:00；黑五决策日为2025-11-28。所有金额统一使用US$，不得混用原始币种。"],
        ["LA-02", "状态词口径", "投流状态只使用高依赖/关注/均衡；证据强度只使用强证据/中等证据/弱证据。强证据=多组独立交叉且关键异常可控；中等证据=有可对照场次但样本少、跨日期或仍有残余混淆；弱证据=单场或关键混淆无法控制。多个弱证据同向时，业务建议最多按中等证据使用并保留复核要求。GMV高低、场次日期早晚或主观优劣不是状态词。"],
        ["LA-03", "投流与自然流量拆分", "付费UV占比=付费UV/(自然UV+付费UV)；自然转化率=自然订单/自然UV；付费转化率=付费订单/付费UV；付费ROAS=付费GMV/投流消耗。付费UV占比≥35%且付费ROAS<2.80为高依赖；占比≥30%或ROAS<2.80但未达高依赖为关注；其余为均衡。归因时禁止只用混合转化率判断内容、主播或排品能力。"],
        ["LA-04", "商品归因与连带", "分段GMV为平台最后讲解归因，不代表净增量。分析SKU A对SKU B的连带时，以A订单中同单含B的比例为连带率，并按首次讲解顺序与首次开始分钟差比较A先讲且B在45分钟内跟讲与反向/对照场次。raw GMV/分钟只是描述值；自然需求调整GMV=分段归因GMV×场次自然GMV占比/日历需求指数，调整效率=自然需求调整GMV合计/讲解分钟合计；无法完全识别的因果边界必须明示。"],
        ["LA-05", "主播与时段共线性", "标准化自然转化率=自然转化率/日历需求指数；多场合并时按自然UV加权。时段效应只可在同平台同主播对照中估计；主播效应优先在同平台同时段对照池中比较。缺少交叉样本时不得写绝对因果，只能给证据强度与复核实验。"],
        ["LA-06", "退货成熟期", "投影退货GMV=已观察退货GMV/对应成熟进度；投影退货率=投影退货GMV/GMV；调整后净GMV=GMV-投影退货GMV。用于跨场次质量比较时，标准化净效率=调整后净GMV/总UV/日历需求指数×1000。成熟进度按场次结束日至复盘基准日的天数查表，14天及以上按100%。"],
        ["LA-07", "基准与目标冲突", "黑五投流复核线为付费ROAS 2.80；高依赖场次不得按GMV同比放大预算。规模、利润、退货风险和库存约束冲突时，先保证可审计口径，再给决策建议。"],
        ["LA-08", "异常场次处理", "高依赖、缺货、推流异常、平台券叠加或资源位场次必须单独标注，不得直接剔除，也不得把异常环境产生的GMV直接视为可复制能力。"],
        ["LA-09", "显式假设", "商品分段的自然GMV按场次自然GMV占比比例分摊，仅用于效率修正；该假设不适用于逐订单利润核算。所有缺失或不可识别信息必须写明假设、边界和复核路径，禁止虚构外部数据。"],
        ["LA-10", "聚合、舍入与审计", "交易与汇总金额用Decimal+ROUND_HALF_UP保留2位；US$/分钟、US$/千UV等单位效率指标保留6位；百分比保留6位；人数、订单和分钟为整数。同一指标先汇总分子分母再计算比率，不得先平均每场比率。关键结果须以真实Excel公式或可回溯明细复核。"],
    ]
    write_sheet(ws, ["规则编号", "规则名称", "规则内容"], rules, [10, 20, 120], f"{BRAND} · 直播历史数据分析口径规则（LA-01~10）")

    ws2 = wb.create_sheet("日历需求指数")
    rows2 = [[d, DEMAND_INDEX[d], "母婴直播类目需求指数，2024同期与2025预售综合校准"] for d in sorted(DEMAND_INDEX)]
    write_sheet(ws2, ["日期", "需求指数", "口径说明"], rows2, [12, 12, 70], f"{BRAND} · 双11周期日历需求指数", fmts={2: NUM6})

    ws3 = wb.create_sheet("类目基准")
    rows3 = [
        ["抖音", "早间场", D("0.027"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
        ["抖音", "下午场", D("0.034"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
        ["抖音", "晚高峰", D("0.039"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
        ["TikTok", "早间场", D("0.025"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
        ["TikTok", "下午场", D("0.031"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
        ["TikTok", "晚高峰", D("0.036"), D("2.80"), D("0.095"), "2025年9~10月母婴直播类目"],
    ]
    write_sheet(ws3, ["平台", "时段", "自然转化率基准", "付费ROAS复核线", "成熟退货率基准", "基准来源"], rows3, [10, 10, 16, 16, 16, 44], f"{BRAND} · 母婴直播类目基准", fmts={3: PCT6, 4: NUM6, 5: PCT6})

    ws4 = wb.create_sheet("退货成熟曲线")
    rows4 = [[k, RETURN_MATURITY[k], "直播渠道母婴类目累计退货成熟比例"] for k in sorted(RETURN_MATURITY)]
    write_sheet(ws4, ["距场次结束日天数", "累计成熟进度", "口径说明"], rows4, [18, 16, 58], f"{BRAND} · 退货成熟期曲线", fmts={2: PCT6})

    ws5 = wb.create_sheet("历史同期参照")
    rows5 = [
        ["2024-11-01~2024-11-11", "抖音", "晚高峰", D("0.041"), D("2.65"), D("0.118"), "10场，2024双11同期"],
        ["2024-11-01~2024-11-11", "抖音", "下午场", D("0.032"), D("2.72"), D("0.104"), "6场，2024双11同期"],
        ["2024-11-01~2024-11-11", "TikTok", "晚高峰", D("0.037"), D("2.58"), D("0.121"), "8场，2024双11同期"],
        ["2024-11-01~2024-11-11", "TikTok", "下午场", D("0.030"), D("2.69"), D("0.109"), "5场，2024双11同期"],
    ]
    write_sheet(ws5, ["历史窗口", "平台", "时段", "自然转化率", "付费ROAS", "成熟退货率", "样本说明"], rows5, [24, 10, 10, 14, 12, 14, 30], f"{BRAND} · 2024双11同期聚合参照", fmts={4: PCT6, 5: NUM6, 6: PCT6})

    ws6 = wb.create_sheet("黑五决策约束")
    rows6 = [
        ["时段窗口", "黑五主力候选窗口为19:30~22:30；如需延长，须单独评估22:30后边际效率"],
        ["主播约束", "同一主播黑五最多2场；赵望舒须配副播；TikTok英文场须由具备英文讲解能力的主播或双语副播覆盖"],
        ["排品约束", "纸尿裤与湿巾库存充足；SN-P6单场最长不超过20分钟；TH-01须保留高客单耐用品讲解位"],
        ["投流约束", "单场付费ROAS低于2.80即降档复盘；高依赖场次预算不得按GMV同比放大"],
        ["验证约束", "黑五至少保留1场商品顺序反向复核和1组同周主播/时段对照"],
        ["连带估值", "FW-80连带订单的平均增量价值参照值=US$39.60/单；排品机会订单可按连带率差值×复盘期锚定SKU订单总规模做等规模静态测算，该值不是黑五销售预测"],
    ]
    write_sheet(ws6, ["约束类型", "约束内容"], rows6, [14, 104], f"{BRAND} · 黑五决策约束")
    wb.save(os.path.join(ATT, "附件05_类目基准与分析口径规则.xlsx"))

# ============================================================
# 3) GT 交付物：真实公式 + OOXML 缓存
# ============================================================
FORMULA_CACHE = {}


def put(ws, r, c, v, fmt=None):
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith("="):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f"{get_column_letter(c)}{r}"] = v[1]
    else:
        cell.value = xval(v)
    if fmt:
        cell.number_format = fmt


def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v, (fmts or {}).get(i))


def write_formula_note(ws, row, ncol):
    ws.cell(row=row, column=1, value="公式说明").font = SECT_FONT
    ws.cell(row=row, column=2, value="带公式单元格均由gen_data.py写入OOXML缓存值，可用Excel或openpyxl data_only回读复核。")
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=ncol)


def session_row(sid):
    return 3 + [s["id"] for s in SESSIONS].index(sid)


def generate_deliverable():
    global FORMULA_CACHE
    FORMULA_CACHE = {}
    wb = Workbook()
    wb.remove(wb.active)

    # ---------- 场次归因总表 ----------
    ws = wb.create_sheet("场次归因总表")
    headers = ["场次ID", "日期", "平台", "时段", "主播", "自然UV", "付费UV", "总UV", "自然订单", "付费订单", "总订单", "GMV", "自然GMV", "付费GMV", "投流消耗", "付费UV占比", "自然转化率", "付费转化率", "付费ROAS", "观察退货GMV", "成熟进度", "投影退货GMV", "投影退货率", "调整后净GMV", "日历需求指数", "标准化净效率", "标准化自然转化率", "投流状态", "归因备注"]
    write_title(ws, f"{BRAND} 双11周期14场直播归因总表（基准日{BASE_DATE.isoformat()}）", len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    notes = {
        "L10": "高投流叠加类目券，须与自然内容能力分开",
        "L12": "需求峰值+高投流+高退货风险叠加",
        "L14": "大促收官场，退货成熟度最低，T+14复核",
        "L06": "低投流依赖下的可复制标杆候选",
    }
    for idx, s in enumerate(SESSIONS, 3):
        put_row(ws, idx, [
            s["id"], s["end_date"], s["platform"], s["slot"], s["host"],
            s["natural_uv"], s["paid_uv"], (f"=F{idx}+G{idx}", s["total_uv"]),
            s["natural_orders"], s["paid_orders"], (f"=I{idx}+J{idx}", s["total_orders"]),
            q2(s["gmv"]), q2(s["natural_gmv"]), q2(s["paid_gmv"]), q2(s["spend"]),
            (f"=G{idx}/H{idx}", s["paid_uv_share"]),
            (f"=I{idx}/F{idx}", s["natural_cvr"]),
            (f"=J{idx}/G{idx}", s["paid_cvr"]),
            (f"=N{idx}/O{idx}", s["paid_roas"]),
            q2(s["observed_return_gmv"]), s["maturity"],
            (f"=ROUND(T{idx}/U{idx},2)", s["projected_return_gmv"]),
            (f"=V{idx}/L{idx}", s["projected_return_rate"]),
            (f"=L{idx}-V{idx}", s["adjusted_net_gmv"]),
            s["demand_index"],
            (f"=X{idx}/H{idx}/Y{idx}*1000", s["quality_index"]),
            (f"=Q{idx}/Y{idx}", s["norm_natural_cvr"]),
            (f'=IF(AND(P{idx}>=0.35,S{idx}<2.8),"高依赖",IF(OR(P{idx}>=0.3,S{idx}<2.8),"关注","均衡"))', s["traffic_class"]),
            notes.get(s["id"], "常规归因"),
        ], {
            2: "yyyy-mm-dd", 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT,
            12: MONEY2, 13: MONEY2, 14: MONEY2, 15: MONEY2,
            16: PCT6, 17: PCT6, 18: PCT6, 19: NUM6, 20: MONEY2, 21: PCT6,
            22: MONEY2, 23: PCT6, 24: MONEY2, 25: NUM6, 26: NUM6, 27: PCT6,
        })
    autowidth(ws, [10, 12, 10, 10, 10, 10, 10, 10, 10, 10, 10, 13, 13, 13, 13, 13, 13, 13, 11, 14, 11, 14, 13, 14, 13, 15, 17, 10, 48])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = "A3"

    # ---------- 投流依赖与自然流量拆分 ----------
    ws2 = wb.create_sheet("投流依赖与自然流量拆分")
    h2 = ["场次ID", "付费UV占比", "付费GMV占比", "投流消耗", "每付费UV成本", "付费ROAS", "自然转化率", "类目自然转化率基准", "标准化自然转化基准倍数", "投流状态", "黑五投流动作"]
    write_title(ws2, "投流依赖与自然流量拆分（高依赖4/关注4/均衡6）", len(h2))
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    benchmark = {("抖音", "早间场"): D("0.027"), ("抖音", "下午场"): D("0.034"), ("抖音", "晚高峰"): D("0.039"), ("TikTok", "早间场"): D("0.025"), ("TikTok", "下午场"): D("0.031"), ("TikTok", "晚高峰"): D("0.036")}
    for idx, s in enumerate(SESSIONS, 3):
        src = session_row(s["id"])
        action = "预算降档复盘，ROAS回到2.80前不按GMV放大" if s["traffic_class"] == "高依赖" else ("设置消耗上限并观察边际ROAS" if s["traffic_class"] == "关注" else "可按测试预算小步加码")
        put_row(ws2, idx, [
            s["id"],
            (f"='场次归因总表'!P{src}", s["paid_uv_share"]),
            (f"='场次归因总表'!N{src}/'场次归因总表'!L{src}", s["paid_gmv"] / s["gmv"]),
            (f"='场次归因总表'!O{src}", s["spend"]),
            (f"='场次归因总表'!O{src}/'场次归因总表'!G{src}", s["spend"] / D(s["paid_uv"])),
            (f"='场次归因总表'!S{src}", s["paid_roas"]),
            (f"='场次归因总表'!Q{src}", s["natural_cvr"]),
            benchmark[(s["platform"], s["slot"])],
            (f"='场次归因总表'!AA{src}/H{idx}", s["norm_natural_cvr"] / benchmark[(s["platform"], s["slot"])]),
            (f"='场次归因总表'!AB{src}", s["traffic_class"]),
            action,
        ], {2: PCT6, 3: PCT6, 4: MONEY2, 5: NUM6, 6: NUM6, 7: PCT6, 8: PCT6, 9: NUM6})
    counts = {
        "高依赖": sum(1 for s in SESSIONS if s["traffic_class"] == "高依赖"),
        "关注": sum(1 for s in SESSIONS if s["traffic_class"] == "关注"),
        "均衡": sum(1 for s in SESSIONS if s["traffic_class"] == "均衡"),
    }
    put_row(ws2, 19, ["高依赖场次", (f'=COUNTIF(J3:J16,"高依赖")', counts["高依赖"]), "关注场次", (f'=COUNTIF(J3:J16,"关注")', counts["关注"]), "均衡场次", (f'=COUNTIF(J3:J16,"均衡")', counts["均衡"])], {2: INT, 4: INT, 6: INT})
    autowidth(ws2, [10, 13, 13, 13, 14, 11, 13, 18, 15, 10, 52])
    wrap_all(ws2, min_row=2)
    ws2.freeze_panes = "A3"

    # ---------- 退货风险校正 ----------
    ws3 = wb.create_sheet("退货风险校正")
    h3 = ["场次ID", "GMV", "已观察退货GMV", "距基准日天数", "成熟进度", "观察退货率", "投影退货GMV", "投影退货率", "上调百分点", "成熟状态", "复核要求"]
    write_title(ws3, f"退货成熟期校正（快照截至{RETURN_SNAPSHOT}）", len(h3))
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    for idx, s in enumerate(SESSIONS, 3):
        status = "已成熟" if s["maturity"] >= D("1") else "未成熟"
        req = "T+14复核后再确认黑五放量" if s["maturity"] < D("0.90") else "按常规复核"
        put_row(ws3, idx, [
            s["id"], q2(s["gmv"]), q2(s["observed_return_gmv"]), s["age_days"], s["maturity"],
            (f"=C{idx}/B{idx}", s["observed_return_rate"]),
            (f"=ROUND(C{idx}/E{idx},2)", s["projected_return_gmv"]),
            (f"=G{idx}/B{idx}", s["projected_return_rate"]),
            (f"=H{idx}-F{idx}", s["projected_return_rate"] - s["observed_return_rate"]),
            status, req,
        ], {2: MONEY2, 3: MONEY2, 5: PCT6, 6: PCT6, 7: MONEY2, 8: PCT6, 9: PCT6})
    put_row(ws3, 19, [
        "合计", (f"=SUM(B3:B16)", TOTALS["gmv"]), (f"=SUM(C3:C16)", TOTALS["observed_return"]), "—", "—",
        (f"=C19/B19", TOTALS["observed_return_rate"]), (f"=SUM(G3:G16)", TOTALS["projected_return"]),
        (f"=G19/B19", TOTALS["projected_return_rate"]), (f"=H19-F19", TOTALS["return_uplift_pp"]), "—", "—",
    ], {2: MONEY2, 3: MONEY2, 6: PCT6, 7: MONEY2, 8: PCT6, 9: PCT6})
    write_formula_note(ws3, 21, len(h3))
    autowidth(ws3, [10, 14, 16, 14, 11, 13, 16, 13, 13, 10, 34])
    wrap_all(ws3, min_row=2)
    ws3.freeze_panes = "A3"

    # ---------- 商品分时证据 ----------
    ws8 = wb.create_sheet("商品分时证据")
    h8 = ["场次ID", "分段ID", "排品顺序", "开始分钟", "结束分钟", "SKU", "讲解分钟", "商品名称", "类目", "归因订单", "销售units", "归因GMV", "自然GMV占比", "日历需求指数", "自然需求调整GMV"]
    write_title(ws8, f"{BRAND} 商品分时证据（126条，含效率调整因子）", len(h8))
    ws8.append(h8)
    style_header(ws8, 2, len(h8))
    for idx, r in enumerate(SEGMENTS, 3):
        put_row(ws8, idx, [
            r["session"], r["segment_id"], r["seq"], r["start"], r["end"], r["sku"], r["minutes"], r["name"], r["category"], r["orders"], r["units"], q2(r["gmv"]), r["natural_gmv_share"], r["demand_index"],
            (f"=L{idx}*M{idx}/N{idx}", r["adjusted_gmv"]),
        ], {3: INT, 4: INT, 5: INT, 7: INT, 10: INT, 11: INT, 12: MONEY2, 13: PCT6, 14: NUM6, 15: MONEY2})
    autowidth(ws8, [10, 12, 10, 10, 10, 12, 10, 26, 14, 10, 10, 13, 13, 13, 17])
    wrap_all(ws8, min_row=2)
    ws8.freeze_panes = "A3"

    # ---------- 商品排品效应分析 ----------
    ws4 = wb.create_sheet("商品排品效应分析")
    h4 = ["SKU", "商品名称", "类目", "归因订单", "归因GMV", "讲解分钟", "raw GMV/分钟", "自然需求调整GMV", "调整GMV/分钟", "排品解释"]
    write_title(ws4, "商品排品效应分析（连带、顺序与讲解时长分离）", len(h4))
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    endseg = len(SEGMENTS) + 2
    product_notes = {
        "DB-NB52": "前置呈现纸尿裤需求，并作为湿巾连带锚点",
        "DB-L38": "效率最高，黑五保持核心纸尿裤位",
        "FW-80": "单品表面效率低，但与纸尿裤连带高度相关，不能独立评价",
        "BC-100": "补充连带品，保持短讲解",
        "SN-R225": "辅食基础转化位；L08局部缺货使效率为保守下限，避免与SN-P6同时拉长",
        "SN-P6": "原始GMV与长讲解、后期大场高度共线，黑五压缩至8~10分钟中段",
        "TH-01": "高客单耐用品讲解位，控制频次避免挤压消耗品转化",
    }
    for i, sku in enumerate(PRODUCT_ORDER, 3):
        agg = PRODUCT_AGG[sku]
        p = PRODUCTS[sku]
        put_row(ws4, i, [
            sku, p["name"], p["category"],
            (f"=SUMIF('商品分时证据'!$F$3:$F${endseg},A{i},'商品分时证据'!$J$3:$J${endseg})", agg["orders"]),
            (f"=SUMIF('商品分时证据'!$F$3:$F${endseg},A{i},'商品分时证据'!$L$3:$L${endseg})", agg["gmv"]),
            (f"=SUMIF('商品分时证据'!$F$3:$F${endseg},A{i},'商品分时证据'!$G$3:$G${endseg})", agg["minutes"]),
            (f"=E{i}/F{i}", agg["raw_pm"]),
            (f"=SUMIF('商品分时证据'!$F$3:$F${endseg},A{i},'商品分时证据'!$O$3:$O${endseg})", agg["adjusted_gmv"]),
            (f"=H{i}/F{i}", agg["adjusted_pm"]),
            product_notes[sku],
        ], {4: INT, 5: MONEY2, 6: INT, 7: NUM6, 8: MONEY2, 9: NUM6})

    ws4.cell(row=12, column=1, value="DB-NB52 × FW-80 连带修正").font = SECT_FONT
    put_row(ws4, 13, ["指标", "纸尿裤先讲", "反向或对照", "差值/机会"])
    style_header(ws4, 13, 4)
    put_row(ws4, 14, ["锚定SKU订单数", ("=SUMIF($B$22:$B$35,\"纸尿裤先讲\",$C$22:$C$35)", PAIR_SUMMARY["after_anchor"]), ("=SUMIF($B$22:$B$35,\"反向或对照\",$C$22:$C$35)", PAIR_SUMMARY["control_anchor"]), "—"], {2: INT, 3: INT})
    put_row(ws4, 15, ["同单连带订单数", ("=SUMIF($B$22:$B$35,\"纸尿裤先讲\",$D$22:$D$35)", PAIR_SUMMARY["after_pair"]), ("=SUMIF($B$22:$B$35,\"反向或对照\",$D$22:$D$35)", PAIR_SUMMARY["control_pair"]), "—"], {2: INT, 3: INT})
    put_row(ws4, 16, ["连带率", ("=B15/B14", PAIR_SUMMARY["after_rate"]), ("=C15/C14", PAIR_SUMMARY["control_rate"]), ("=B16-C16", PAIR_SUMMARY["diff"])], {2: PCT6, 3: PCT6, 4: PCT6})
    put_row(ws4, 17, ["锚定规模/等规模机会订单", ("=SUM(C22:C35)", PAIR_SUMMARY["total_anchor"]), "—", ("=D16*B17", PAIR_SUMMARY["opportunity_orders"])], {2: INT, 4: NUM6})
    put_row(ws4, 18, ["连带GMV机会(US$)", "按US$39.60/单", "—", ("=ROUND(D17*39.6,2)", PAIR_SUMMARY["opportunity_gmv"])], {4: MONEY2})
    put_row(ws4, 20, ["证据边界", "逐场先讲组连带率13.095238%~15.384615%，对照组6.666667%~8.333333%，方向稳定；但该差值仍为条件关联修正，样本非随机实验。机会订单为复盘期锚定规模等比例静态测算，不是黑五销售预测；黑五保留1场反向顺序复核。", "—", "—"])
    put_row(ws4, 21, ["场次ID", "组别", "锚定SKU订单数", "同单连带订单数"])
    style_header(ws4, 21, 4)
    for rr, pr in enumerate(PAIR_ROWS, 22):
        put_row(ws4, rr, [pr["session"], pr["group"], pr["anchor_orders"], pr["pair_orders"]], {3: INT, 4: INT})
    autowidth(ws4, [12, 28, 14, 13, 14, 11, 15, 17, 15, 56])
    wrap_all(ws4, min_row=2)
    ws4.freeze_panes = "A3"

    # ---------- 主播与时段对照拆解 ----------
    ws5 = wb.create_sheet("主播与时段对照拆解")
    h5 = ["主播", "平台", "晚高峰场次", "下午场场次", "晚高峰标准化自然转化率", "下午场标准化自然转化率", "晚高峰提升", "证据强度", "边界说明"]
    write_title(ws5, "主播与时段共线性拆解（只使用可对照场次）", len(h5))
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    rowmap = {sid: session_row(sid) for sid in SMAP}
    for rr, tc in enumerate(TIME_CONTRASTS, 3):
        evs = "+".join(tc["evening"])
        afs = "+".join(tc["afternoon"])
        if len(tc["evening"]) == 1:
            ef = f"='场次归因总表'!AA{rowmap[tc['evening'][0]]}"
        else:
            terms = "+".join([f"'场次归因总表'!AA{rowmap[x]}*'场次归因总表'!F{rowmap[x]}" for x in tc["evening"]])
            dens = "+".join([f"'场次归因总表'!F{rowmap[x]}" for x in tc["evening"]])
            ef = f"=({terms})/({dens})"
        if len(tc["afternoon"]) == 1:
            af = f"='场次归因总表'!AA{rowmap[tc['afternoon'][0]]}"
        else:
            terms = "+".join([f"'场次归因总表'!AA{rowmap[x]}*'场次归因总表'!F{rowmap[x]}" for x in tc["afternoon"]])
            dens = "+".join([f"'场次归因总表'!F{rowmap[x]}" for x in tc["afternoon"]])
            af = f"=({terms})/({dens})"
        put_row(ws5, rr, [
            tc["host"], tc["platform"], evs, afs,
            (ef, tc["evening_value"]), (af, tc["afternoon_value"]),
            (f"=E{rr}/F{rr}-1", tc["uplift"]), "中等证据",
            "排品结构未完全随机，跨日期对照已除以日历需求指数；付费溢出未完全识别，仍需黑五同周AB复核",
        ], {5: PCT6, 6: PCT6, 7: PCT6})

    ws5.cell(row=8, column=1, value="抖音晚高峰主播对照池").font = SECT_FONT
    put_row(ws5, 9, ["主播", "证据场次", "标准化自然转化率", "周雨眠相对提升", "样本数", "证据边界"])
    style_header(ws5, 9, 6)
    zhou_value = HOST_COMPARISON[0]["value"]
    for rr, hc in enumerate(HOST_COMPARISON, 10):
        if len(hc["sessions"]) == 1:
            fx = f"='场次归因总表'!AA{rowmap[hc['sessions'][0]]}"
        else:
            terms = "+".join([f"'场次归因总表'!AA{rowmap[x]}*'场次归因总表'!F{rowmap[x]}" for x in hc["sessions"]])
            dens = "+".join([f"'场次归因总表'!F{rowmap[x]}" for x in hc["sessions"]])
            fx = f"=({terms})/({dens})"
        rel = zhou_value / hc["value"] - D("1")
        put_row(ws5, rr, [
            hc["host"], "+".join(hc["sessions"]), (fx, hc["value"]),
            (f"=$C$10/C{rr}-1", rel), len(hc["sessions"]), hc["evidence"],
        ], {3: PCT6, 4: PCT6, 5: INT})
    put_row(ws5, 15, ["结论", "周雨眠在抖音晚高峰对照池最高，但主播样本小且与日期、投流共线；黑五采用“主力建议+副播验证”而非绝对因果结论。", "—", "—", "—", "—"])
    autowidth(ws5, [10, 10, 16, 16, 22, 22, 14, 12, 60])
    wrap_all(ws5, min_row=2)
    ws5.freeze_panes = "A3"

    # ---------- 黑五排品与时段建议 ----------
    ws6 = wb.create_sheet("黑五排品与时段建议")
    h6 = ["决策域", "黑五建议", "核心证据", "量化阈值/目标", "执行责任", "验证与退出条件"]
    write_title(ws6, f"{BRAND} 黑五（{BLACK_FRIDAY}）排品、时段、主播与投流建议", len(h6))
    ws6.append(h6)
    style_header(ws6, 2, len(h6))
    recs = [
        ["时段", "19:30~22:30作为主力窗口；22:30后只做高意向收尾并单独埋点验证，不把延长时段直接纳入放量模板", "三组同平台同主播对照的晚高峰标准化自然转化率提升13.880683%~14.062501%", "晚高峰主力GMV占比≥60%", "直播运营", "黑五同周保留下午场对照；若提升<5个百分点则重估"],
        ["主播", "周雨眠担任黄金档主播；林潇然稳定备选或跨平台；陈以宁负责TikTok晚高峰；赵望舒副播或非黄金档验证", "抖音晚高峰标准化自然转化率：周雨眠4.673000%、林潇然4.096990%、陈以宁3.878719%、赵望舒3.537593%", "周雨眠最多2场；赵望舒须配许知夏", "主播运营", "若周雨眠场自然转化率低于类目基准1.10倍，启用林潇然替换"],
        ["排品顺序", "DB-NB52/DB-L38纸尿裤前置承接需求，FW-80在45分钟内跟讲", "纸尿裤先讲连带率14.055794% vs 对照7.142857%，差6.912937个百分点", "连带GMV机会约US$3126.25", "排品负责人", "保留1场反向顺序复核；差值<3个百分点时停止统一前置"],
        ["时长分配", "SN-P6压缩为8~10分钟中段转化位，不再使用20分钟长开场", "SN-P6 raw GMV/分钟US$311.295833，自然需求调整后仅US$206.696671/分钟，低于DB-L38/DB-NB52/TH-01", "SN-P6单场≤10分钟；纸尿裤合计≥28分钟", "排品负责人", "若调整后效率连续2场进入前三再恢复12分钟测试"],
        ["投流", "高依赖场次预算不按GMV同比放大；所有黑五场次以ROAS 2.80为复核线", "高依赖场次L10/L12/L13/L14；L12 ROAS 2.000000、L14 ROAS 2.200000", "付费UV占比预警线35%；ROAS<2.80降档", "投放负责人", "每30分钟看边际ROAS；连续两窗口<2.20即暂停加投"],
        ["退货复核", "L14式大场保留规模测试，但黑五后按T+14成熟退货率复核", "L14观察退货率11.059997%，成熟调整后15.799998%，高于9.500000%类目成熟退货基准约6.299998个百分点", "成熟退货率>13%的场次不得进入下一轮放量模板", "数据分析师", "T+14复核实际退货与投影差；误差>2个百分点则更新成熟曲线"],
    ]
    for rr, row in enumerate(recs, 3):
        put_row(ws6, rr, row)
    autowidth(ws6, [12, 52, 62, 34, 14, 52])
    wrap_all(ws6, min_row=2)
    ws6.freeze_panes = "A3"

    # ---------- 执行摘要与决策（放在第一张） ----------
    ws0 = wb.create_sheet("执行摘要与决策", 0)
    h0 = ["指标", "数值", "公式/口径", "管理含义", "证据位置"]
    write_title(ws0, f"{BRAND} 双11周期直播历史数据分析执行摘要（14场，基准日{BASE_DATE.isoformat()}）", len(h0))
    ws0.append(h0)
    style_header(ws0, 2, len(h0))
    high_count = counts["高依赖"]
    attention_count = counts["关注"]
    balanced_count = counts["均衡"]
    best_quality = max(s["quality_index"] for s in SESSIONS)
    rows0 = [
        ("直播场次", ("=COUNTA('场次归因总表'!A3:A16)", TOTALS["sessions"]), "2025-10-25~2025-11-11", "复盘范围", "附件01"),
        ("总UV", ("=SUM('场次归因总表'!H3:H16)", TOTALS["uv"]), "自然UV+付费UV", "流量规模", "附件04"),
        ("总订单", ("=SUM('场次归因总表'!K3:K16)", TOTALS["orders"]), "自然订单+付费订单", "成交规模", "附件01/04"),
        ("总GMV", ("=SUM('场次归因总表'!L3:L16)", TOTALS["gmv"]), "14场GMV合计，US$", "成交规模", "附件01"),
        ("混合转化率", ("=B5/B4", TOTALS["blended_cvr"]), "总订单/总UV", "只能作总盘描述", "LA-03"),
        ("自然转化率", ("=SUM('场次归因总表'!I3:I16)/SUM('场次归因总表'!F3:F16)", TOTALS["natural_cvr"]), "自然订单/自然UV", "内容能力核心指标", "附件04"),
        ("付费转化率", ("=SUM('场次归因总表'!J3:J16)/SUM('场次归因总表'!G3:G16)", TOTALS["paid_cvr"]), "付费订单/付费UV", "投放流量质量", "附件04"),
        ("整体付费ROAS", ("=SUM('场次归因总表'!N3:N16)/SUM('场次归因总表'!O3:O16)", TOTALS["roas"]), "付费GMV/投流消耗", "低于2.80复核线", "附件04/LA-07"),
        ("观察退货率", ("=SUM('场次归因总表'!T3:T16)/SUM('场次归因总表'!L3:L16)", TOTALS["observed_return_rate"]), "已观察退货GMV/GMV", "未成熟描述值", "附件01"),
        ("投影退货率", ("=SUM('场次归因总表'!V3:V16)/SUM('场次归因总表'!L3:L16)", TOTALS["projected_return_rate"]), "投影退货GMV/GMV", "黑五风险校正值", "LA-06"),
        ("高依赖/关注/均衡场次", (f'=COUNTIF(\'场次归因总表\'!AB3:AB16,"高依赖")&"/"&COUNTIF(\'场次归因总表\'!AB3:AB16,"关注")&"/"&COUNTIF(\'场次归因总表\'!AB3:AB16,"均衡")', f"{high_count}/{attention_count}/{balanced_count}"), "LA-03分类", "投流预算不能按GMV机械放大", "投流拆分"),
        ("最高标准化净效率", ("=MAX('场次归因总表'!Z3:Z16)", best_quality), "调整后净GMV/总UV/日历需求指数×1000", "L06为标杆候选", "场次归因总表"),
    ]
    for rr, row in enumerate(rows0, 3):
        fmt = PCT6 if row[0] in {"混合转化率", "自然转化率", "付费转化率", "观察退货率", "投影退货率"} else (MONEY2 if row[0] == "总GMV" else (NUM6 if row[0] in {"整体付费ROAS", "最高标准化净效率"} else INT))
        put_row(ws0, rr, list(row), {2: fmt})
    start = len(rows0) + 5
    ws0.cell(row=start, column=1, value="结论摘要").font = SECT_FONT
    conclusions = [
        "晚高峰存在稳定增益：三组同平台同主播对照提升13.880683%~14.062501%，但仍需黑五同周AB复核。",
        "L06标准化净效率US$3804.611650/千UV，是低投流依赖下的标杆候选；质量前五为L06/L01/L02/L09/L05；L14 GMV最高但受高投流与退货未成熟影响，标准化净效率US$2819.149967/千UV未进前五；L12为US$2167.221869/千UV，是晚高峰最低。",
        "DB-NB52先讲、FW-80在45分钟内跟讲的连带率高6.912937个百分点；黑五统一采用纸尿裤前置、湿巾跟讲，并保留1场反向复核。",
        "SN-P6原始GMV与长讲解、后期高需求大场高度共线，调整后效率低于纸尿裤与TH-01；黑五压缩至8~10分钟中段。",
        "黑五投流以ROAS 2.80为复核线，高依赖场次不按GMV同比放大；L14式大场须T+14按成熟退货率复核。",
    ]
    for i, txt in enumerate(conclusions, start + 1):
        ws0.cell(row=i, column=1, value=f"结论{i - start}")
        ws0.cell(row=i, column=2, value=txt)
        ws0.merge_cells(start_row=i, start_column=2, end_row=i, end_column=5)
    write_formula_note(ws0, start + 7, len(h0))
    autowidth(ws0, [22, 18, 38, 34, 22])
    wrap_all(ws0, min_row=2)
    ws0.freeze_panes = "A3"

    # ---------- 口径说明与血缘 ----------
    ws7 = wb.create_sheet("口径说明与血缘")
    h7 = ["项目", "口径/结论", "证据位置", "备注"]
    write_title(ws7, "口径说明、显式假设、容差与数据血缘", len(h7))
    ws7.append(h7)
    style_header(ws7, 2, len(h7))
    rows7 = [
        ["范围", "2025-10-25~2025-11-11共14场抖音/TikTok直播；复盘基准日2025-11-16", "附件01/附件05 LA-01", "金额统一US$"],
        ["统计分母", "比率先汇总分子分母再计算，不平均单场比率；自然/付费严格分开", "附件04/LA-03", "混合转化率只用于总盘描述"],
        ["投流状态", "高依赖=付费UV占比≥35%且ROAS<2.80；关注=占比≥30%或ROAS<2.80但未达高依赖；其余均衡", "附件05 LA-03", "高依赖4/关注4/均衡6"],
        ["商品归因", "分段GMV为平台最后讲解归因；连带用同单包含关系修正；raw GMV/分钟不作因果", "附件02/LA-04", "纸尿裤先讲连带差6.912937个百分点"],
        ["效率调整", "自然需求调整GMV=归因GMV×场次自然GMV占比/日历需求指数", "附件02/04/05/LA-04/09", "比例分摊是显式假设，不用于逐订单利润"],
        ["主播/时段", "标准化自然转化率=自然转化率/日历需求指数；只用同平台同主播或同平台同时段对照", "附件03/05/LA-05", "证据不足处标中等或弱证据"],
        ["退货校正", "投影退货GMV=观察退货GMV/成熟进度；14天及以上成熟进度100%", "附件01退货快照/附件05成熟曲线", "L14成熟进度70%"],
        ["容差", "金额与单位效率容差US$0.01；百分比0.000100个百分点；计数0误差", "附件05 LA-10", "Decimal+ROUND_HALF_UP"],
        ["数据血缘", "场次结果←附件01；商品分时与连带←附件02；主播←附件03；投流与自然流量←附件04；口径/基准/成熟曲线←附件05", "附件01~05", "所有关键数字可复算"],
    ]
    for r in rows7:
        ws7.append(r)
    autowidth(ws7, [16, 88, 34, 42])
    wrap_all(ws7, min_row=2)

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

    out = os.path.join(DEL, "直播历史数据分析报告.xlsx")
    wb.save(out)
    apply_cached_values_to_xlsx(out, FORMULA_CACHE)
    return out

# ============================================================
# 4) OOXML 缓存注入与回读验证
# ============================================================
def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with open(xlsx_path, "rb") as f:
        raw = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw), "r")
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        rid_to_target[rel.attrib["Id"]] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f".//{{{ns}}}sheet"):
        rid = sh.attrib[f"{{{rel_ns}}}id"]
        target_to_sheet[rid_to_target[rid]] = sh.attrib["name"]
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sheet = target_to_sheet.get(item.filename)
            if sheet and sheet in cache_by_sheet:
                root = ET.fromstring(data)
                sheet_cache = cache_by_sheet[sheet]
                for c_el in root.findall(f".//{{{ns}}}c"):
                    ref = c_el.attrib.get("r")
                    if ref not in sheet_cache:
                        continue
                    val = sheet_cache[ref]
                    v_el = c_el.find(f"{{{ns}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                    if isinstance(val, bool):
                        c_el.attrib["t"] = "b"
                        v_el.text = "1" if val else "0"
                    elif isinstance(val, (int, float, Decimal)):
                        c_el.attrib.pop("t", None)
                        v_el.text = str(val)
                    else:
                        c_el.attrib["t"] = "str"
                        v_el.text = str(val)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, "wb") as f:
        f.write(out_buf.getvalue())


def validate_cached_values(xlsx_path, cache_by_sheet):
    wbv = openpyxl.load_workbook(xlsx_path, data_only=True)
    errors = []
    checked = 0
    for sheet, cells in cache_by_sheet.items():
        ws = wbv[sheet]
        for ref, expected in cells.items():
            actual = ws[ref].value
            checked += 1
            if isinstance(expected, (int, float, Decimal)) and not isinstance(expected, bool):
                if actual is None or abs(float(actual) - float(expected)) > 1e-8:
                    errors.append(f"{sheet}!{ref}: expected {expected}, got {actual}")
            elif str(actual) != str(expected):
                errors.append(f"{sheet}!{ref}: expected {expected}, got {actual}")
    wbv.close()
    return checked, errors

# ============================================================
# 5) stats.json
# ============================================================
def jsonable(x):
    if isinstance(x, Decimal):
        return float(x)
    if isinstance(x, date):
        return x.isoformat()
    if isinstance(x, dict):
        return {k: jsonable(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [jsonable(v) for v in x]
    return x


def build_stats(deliverable_path, formula_checked, formula_errors):
    quality_rank = sorted(((s["id"], s["quality_index"]) for s in SESSIONS), key=lambda x: x[1], reverse=True)
    stats = dict(
        tid=TID,
        scenario=f"{BRAND} 双11周期14场直播历史数据分析",
        brand=BRAND,
        scope=dict(start="2025-10-25", end="2025-11-11", sessions=len(SESSIONS), base_date=BASE_DATE.isoformat(), return_snapshot=RETURN_SNAPSHOT, currency="US$"),
        totals=TOTALS,
        classification=dict(
            high=[s["id"] for s in SESSIONS if s["traffic_class"] == "高依赖"],
            attention=[s["id"] for s in SESSIONS if s["traffic_class"] == "关注"],
            balanced=[s["id"] for s in SESSIONS if s["traffic_class"] == "均衡"],
        ),
        sessions=[dict(
            id=s["id"], date=s["date"], platform=s["platform"], slot=s["slot"], host=s["host"],
            total_uv=s["total_uv"], total_orders=s["total_orders"], gmv=s["gmv"],
            paid_uv_share=s["paid_uv_share"], natural_cvr=s["natural_cvr"], paid_cvr=s["paid_cvr"],
            paid_roas=s["paid_roas"], observed_return_rate=s["observed_return_rate"],
            maturity=s["maturity"], projected_return_rate=s["projected_return_rate"],
            adjusted_net_gmv=s["adjusted_net_gmv"], quality_index=s["quality_index"], traffic_class=s["traffic_class"],
        ) for s in SESSIONS],
        quality_rank=quality_rank,
        returns=dict(
            observed_gmv=TOTALS["observed_return"], observed_rate=TOTALS["observed_return_rate"],
            projected_gmv=TOTALS["projected_return"], projected_rate=TOTALS["projected_return_rate"],
            uplift_pp=TOTALS["return_uplift_pp"],
            l14_observed=SMAP["L14"]["observed_return_rate"], l14_projected=SMAP["L14"]["projected_return_rate"],
        ),
        product=dict(
            aggregate={sku: PRODUCT_AGG[sku] for sku in PRODUCT_ORDER},
            pair=PAIR_SUMMARY,
            sequence_evidence_rows=len(SEGMENTS),
        ),
        time_effect=[dict(host=t["host"], platform=t["platform"], evening=t["evening_value"], afternoon=t["afternoon_value"], uplift=t["uplift"]) for t in TIME_CONTRASTS],
        host_effect=HOST_COMPARISON,
        deliverable=dict(file=os.path.basename(deliverable_path), sheets=9, segment_rows=len(SEGMENTS), formula_cache_cells=formula_checked, formula_validation_errors=len(formula_errors)),
    )
    path = os.path.join(TMP, "stats.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(jsonable(stats), f, ensure_ascii=False, indent=1)
    return path


def main():
    write_attachment01()
    write_attachment02()
    write_attachment03()
    write_attachment04()
    write_attachment05()
    deliverable = generate_deliverable()
    checked, errors = validate_cached_values(deliverable, FORMULA_CACHE)
    stats_path = build_stats(deliverable, checked, errors)
    print("\nFILES WRITTEN")
    for f in sorted(os.listdir(ATT)):
        print(" att:", f)
    for f in sorted(os.listdir(DEL)):
        print(" del:", f)
    print(" stats:", stats_path)
    print("KEY total_gmv", q2(TOTALS["gmv"]), "orders", TOTALS["orders"], "uv", TOTALS["uv"],
          "roas", q6(TOTALS["roas"]), "formula_cache", checked, "errors", len(errors))
    if errors:
        raise SystemExit("formula cache validation failed: " + "; ".join(errors[:5]))


if __name__ == "__main__":
    main()
