#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037416082722579 直播场控运营工作流 > 监控直播商品转化（P1，meta_hit=true）
场景：棉朵BloomBaby 2026-11-24 日常日播商品转化监控。
核心机制为 GPM/CTR/商品转化率/退款率复算、平台×场次类型分档目标、
商品级引流/转化/质量异常分类、大件结构性偏低区分、排品资源证据联动。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有统计均由明细重算。
"""
import json
import os
import sys
from collections import Counter, defaultdict

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037416082722579"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BIZ_DATE = "2026-11-24"
REPORT_DATE = "2026-11-25"
CURRENCY = "CNY"

# ------------------------- 基础事实：场次、SKU、商品明细 -------------------------
SESSIONS = [
    {"session_id": "DY-20261124-AM", "platform": "抖音", "session_type": "早场", "start": "08:00", "end": "11:00", "uv": 20000, "target_gpm": 750},
    {"session_id": "TM-20261124-AM", "platform": "天猫", "session_type": "早场", "start": "09:00", "end": "12:00", "uv": 19000, "target_gpm": 700},
    {"session_id": "KS-20261124-MD", "platform": "快手", "session_type": "午场", "start": "12:00", "end": "15:00", "uv": 26000, "target_gpm": 650},
    {"session_id": "DY-20261124-EV", "platform": "抖音", "session_type": "晚场", "start": "19:00", "end": "23:00", "uv": 42000, "target_gpm": 1000},
    {"session_id": "TM-20261124-EV", "platform": "天猫", "session_type": "晚场", "start": "20:00", "end": "23:00", "uv": 30000, "target_gpm": 900},
    {"session_id": "KS-20261124-EV", "platform": "快手", "session_type": "晚场", "start": "19:30", "end": "22:30", "uv": 21000, "target_gpm": 800},
]
SESSION_BY_ID = {s["session_id"]: s for s in SESSIONS}

SKU_MASTER = {
    "NB-DB01-M": {"product": "夜用纸尿裤M码", "cat": "纸尿裤耗材", "price": 129, "list_price": 159, "large": False, "note": "高频耗材，夜间续航卖点"},
    "NB-DB01-L": {"product": "日用纸尿裤L码", "cat": "纸尿裤耗材", "price": 139, "list_price": 169, "large": False, "note": "高频耗材，轻薄透气卖点"},
    "NB-Pull-XL": {"product": "拉拉裤XL码", "cat": "纸尿裤耗材", "price": 149, "list_price": 179, "large": False, "note": "学步期耗材，尺码复购强"},
    "FW-80": {"product": "婴儿手口湿巾80抽", "cat": "洗护耗材", "price": 49, "list_price": 59, "large": False, "note": "低客单加购款"},
    "FW-80-6": {"product": "婴儿手口湿巾6包装", "cat": "洗护耗材", "price": 119, "list_price": 149, "large": False, "note": "组合装，家庭囤货"},
    "IF-800-2": {"product": "婴幼儿配方奶粉2段", "cat": "婴幼儿食品", "price": 328, "list_price": 368, "large": False, "note": "食品类，质量与批次敏感"},
    "CM-50": {"product": "婴儿护臀膏", "cat": "洗护用品", "price": 59, "list_price": 79, "large": False, "note": "低客单功效洗护"},
    "BW-300": {"product": "婴儿洗发沐浴露二合一", "cat": "洗护用品", "price": 79, "list_price": 99, "large": False, "note": "低客单洗护补充款"},
    "BF-150": {"product": "防胀气奶瓶150ml", "cat": "喂养用品", "price": 89, "list_price": 109, "large": False, "note": "喂养用品，材质与防胀气卖点"},
    "SC-250": {"product": "防漏吸管杯", "cat": "喂养用品", "price": 69, "list_price": 89, "large": False, "note": "低客单喂养补充款"},
    "FM-02": {"product": "婴儿辅食机", "cat": "喂养电器", "price": 399, "list_price": 499, "large": False, "note": "中客单电器，演示依赖强"},
    "TK-100": {"product": "早教积木套装", "cat": "玩具", "price": 159, "list_price": 199, "large": False, "note": "益智玩具，礼赠属性"},
    "MP-60": {"product": "婴儿隔尿垫", "cat": "床品家居", "price": 99, "list_price": 129, "large": False, "note": "低客单床品补充款"},
    "BS-4SET": {"product": "婴儿床品四件套", "cat": "床品家居", "price": 269, "list_price": 329, "large": False, "note": "中客单床品，材质展示依赖强"},
    "CM-90": {"product": "护脊婴儿床垫", "cat": "床品家居", "price": 699, "list_price": 899, "large": False, "note": "准大件但未达800元大件线"},
    "BB-1000": {"product": "轻便折叠婴儿车", "cat": "出行大件", "price": 1299, "list_price": 1599, "large": True, "note": "高客单出行大件"},
    "CS-200": {"product": "提篮式安全座椅", "cat": "出行大件", "price": 1599, "list_price": 1899, "large": True, "note": "高客单安全大件"},
}

# session, sku, exposure, clicks, orders, units, refund_amount
RECORD_ROWS = [
    ("DY-20261124-AM", "NB-DB01-M", 3000, 220, 35, 42, 129),
    ("DY-20261124-AM", "FW-80-6", 2400, 150, 22, 28, 0),
    ("DY-20261124-AM", "CM-50", 2200, 150, 24, 25, 59),
    ("DY-20261124-AM", "BF-150", 2000, 132, 18, 20, 108),
    ("DY-20261124-AM", "FM-02", 1800, 96, 8, 8, 0),
    ("DY-20261124-AM", "TK-100", 1600, 70, 7, 8, 0),
    ("TM-20261124-AM", "NB-DB01-L", 2800, 168, 18, 20, 139),
    ("TM-20261124-AM", "FW-80", 2200, 96, 9, 12, 0),
    ("TM-20261124-AM", "IF-800-2", 2400, 170, 14, 16, 328),
    ("TM-20261124-AM", "SC-250", 2000, 78, 7, 8, 0),
    ("TM-20261124-AM", "MP-60", 1800, 112, 11, 13, 0),
    ("TM-20261124-AM", "BS-4SET", 1600, 112, 9, 9, 0),
    ("KS-20261124-MD", "NB-Pull-XL", 2500, 117, 12, 14, 0),
    ("KS-20261124-MD", "FW-80-6", 2200, 132, 14, 18, 80),
    ("KS-20261124-MD", "BW-300", 1800, 70, 7, 8, 0),
    ("KS-20261124-MD", "BF-150", 1900, 120, 16, 18, 0),
    ("KS-20261124-MD", "FM-02", 1700, 110, 10, 10, 0),
    ("KS-20261124-MD", "CM-90", 1500, 105, 8, 8, 280),
    ("DY-20261124-EV", "NB-DB01-L", 4200, 286, 45, 52, 278),
    ("DY-20261124-EV", "IF-800-2", 3600, 180, 20, 24, 328),
    ("DY-20261124-EV", "FM-02", 3000, 160, 12, 12, 240),
    ("DY-20261124-EV", "BB-1000", 2800, 130, 9, 9, 0),
    ("DY-20261124-EV", "TK-100", 2400, 108, 10, 12, 0),
    ("DY-20261124-EV", "SC-250", 2200, 70, 8, 9, 0),
    ("TM-20261124-EV", "NB-Pull-XL", 3600, 240, 36, 42, 149),
    ("TM-20261124-EV", "FW-80-6", 2800, 140, 18, 24, 0),
    ("TM-20261124-EV", "BF-150", 2400, 132, 17, 18, 0),
    ("TM-20261124-EV", "BS-4SET", 2200, 120, 11, 11, 0),
    ("TM-20261124-EV", "CM-90", 2000, 112, 9, 9, 250),
    ("TM-20261124-EV", "CS-200", 1800, 92, 5, 5, 0),
    ("KS-20261124-EV", "NB-DB01-M", 3200, 230, 34, 40, 129),
    ("KS-20261124-EV", "FW-80", 2400, 110, 12, 15, 0),
    ("KS-20261124-EV", "CM-50", 2000, 132, 18, 20, 45),
    ("KS-20261124-EV", "BW-300", 1900, 86, 8, 9, 0),
    ("KS-20261124-EV", "BB-1000", 2600, 125, 8, 8, 800),
    ("KS-20261124-EV", "MP-60", 1800, 75, 7, 8, 0),
]

# 排品资源事实。字段：上架顺序、首次讲解分钟、讲解时长、讲解轮次、资源位、商品角色、库存状态、价格锚点动作。
def res(order, first, minutes, rounds, slot, role, stock, anchor):
    return {
        "shelf_order": order, "first_explain_min": first, "explain_minutes": minutes,
        "explain_rounds": rounds, "resource_slot": slot, "product_role": role,
        "stock_status": stock, "price_anchor_action": anchor,
    }

RESOURCE = {
    ("DY-20261124-AM", "NB-DB01-M"): res(1, 8, 14, 3, "前排主推位", "引流爆款", "库存充足", "券后价+囤货装对比"),
    ("DY-20261124-AM", "FW-80-6"): res(2, 24, 10, 2, "前排主推位", "走量耗材", "库存充足", "6包装单包折算价"),
    ("DY-20261124-AM", "CM-50"): res(4, 62, 7, 2, "中腰资源位", "利润补充款", "库存充足", "成分卖点+组合价"),
    ("DY-20261124-AM", "BF-150"): res(3, 45, 8, 2, "中腰资源位", "喂养重点款", "库存充足", "防胀气演示+券后价"),
    ("DY-20261124-AM", "FM-02"): res(5, 95, 6, 1, "中腰资源位", "电器利润款", "库存充足", "辅食演示+分期提示"),
    ("DY-20261124-AM", "TK-100"): res(6, 118, 5, 1, "尾部资源位", "玩具补充款", "库存充足", "价格锚点弱"),
    ("TM-20261124-AM", "NB-DB01-L"): res(1, 10, 12, 3, "前排主推位", "引流爆款", "库存充足", "尺码囤货价"),
    ("TM-20261124-AM", "FW-80"): res(5, 102, 5, 1, "尾部资源位", "低客单加购", "库存充足", "加购价弱展示"),
    ("TM-20261124-AM", "IF-800-2"): res(2, 28, 12, 3, "前排主推位", "食品重点款", "库存充足", "罐装价+配方背书"),
    ("TM-20261124-AM", "SC-250"): res(6, 128, 4, 1, "尾部资源位", "低客单补充款", "库存充足", "价格锚点弱"),
    ("TM-20261124-AM", "MP-60"): res(4, 76, 6, 2, "中腰资源位", "床品补充款", "库存充足", "组合价"),
    ("TM-20261124-AM", "BS-4SET"): res(3, 52, 8, 2, "中腰资源位", "床品利润款", "库存充足", "面料对比弱"),
    ("KS-20261124-MD", "NB-Pull-XL"): res(1, 7, 11, 3, "前排主推位", "引流爆款", "库存充足", "拉拉裤囤货价"),
    ("KS-20261124-MD", "FW-80-6"): res(2, 22, 9, 2, "前排主推位", "走量耗材", "库存充足", "单包折算价"),
    ("KS-20261124-MD", "BW-300"): res(6, 132, 3, 1, "尾部资源位", "洗护补充款", "库存充足", "价格锚点弱"),
    ("KS-20261124-MD", "BF-150"): res(3, 45, 7, 2, "中腰资源位", "喂养重点款", "库存充足", "防胀气演示"),
    ("KS-20261124-MD", "FM-02"): res(4, 72, 8, 2, "中腰资源位", "电器利润款", "库存充足", "辅食演示"),
    ("KS-20261124-MD", "CM-90"): res(5, 98, 10, 2, "中腰资源位", "准大件利润款", "库存充足", "护脊卖点+分期"),
    ("DY-20261124-EV", "NB-DB01-L"): res(1, 8, 15, 4, "前排主推位", "引流爆款", "库存充足", "券后价+囤货装对比"),
    ("DY-20261124-EV", "IF-800-2"): res(2, 30, 12, 3, "前排主推位", "食品重点款", "库存充足", "罐装价+配方背书"),
    ("DY-20261124-EV", "FM-02"): res(4, 88, 8, 2, "中腰资源位", "电器利润款", "库存充足", "辅食演示+分期提示"),
    ("DY-20261124-EV", "BB-1000"): res(3, 58, 14, 3, "大件专属位", "大件GMV款", "库存充足", "折叠演示+分期"),
    ("DY-20261124-EV", "TK-100"): res(5, 130, 5, 1, "尾部资源位", "玩具补充款", "库存充足", "礼赠卖点弱"),
    ("DY-20261124-EV", "SC-250"): res(6, 185, 3, 1, "尾部资源位", "低客单补充款", "库存充足", "价格锚点弱"),
    ("TM-20261124-EV", "NB-Pull-XL"): res(1, 9, 13, 3, "前排主推位", "引流爆款", "库存充足", "拉拉裤囤货价"),
    ("TM-20261124-EV", "FW-80-6"): res(2, 25, 8, 2, "前排主推位", "走量耗材", "库存充足", "单包折算价"),
    ("TM-20261124-EV", "BF-150"): res(4, 72, 7, 2, "中腰资源位", "喂养重点款", "库存充足", "防胀气演示"),
    ("TM-20261124-EV", "BS-4SET"): res(5, 104, 7, 2, "中腰资源位", "床品利润款", "库存充足", "面料对比"),
    ("TM-20261124-EV", "CM-90"): res(3, 48, 10, 2, "中腰资源位", "准大件利润款", "库存充足", "护脊卖点+分期"),
    ("TM-20261124-EV", "CS-200"): res(6, 132, 12, 2, "大件专属位", "大件GMV款", "库存充足", "安全认证+安装演示"),
    ("KS-20261124-EV", "NB-DB01-M"): res(1, 7, 12, 3, "前排主推位", "引流爆款", "库存充足", "券后价+囤货装对比"),
    ("KS-20261124-EV", "FW-80"): res(4, 70, 5, 1, "中腰资源位", "低客单加购", "库存充足", "加购价"),
    ("KS-20261124-EV", "CM-50"): res(3, 46, 6, 2, "中腰资源位", "利润补充款", "库存充足", "成分卖点+组合价"),
    ("KS-20261124-EV", "BW-300"): res(5, 96, 5, 1, "中腰资源位", "洗护补充款", "库存充足", "温和配方卖点"),
    ("KS-20261124-EV", "BB-1000"): res(2, 28, 15, 3, "大件专属位", "大件GMV款", "库存充足", "折叠演示+分期"),
    ("KS-20261124-EV", "MP-60"): res(6, 122, 4, 1, "尾部资源位", "床品补充款", "库存充足", "组合价弱"),
}

# ------------------------- 计算与分类 -------------------------
def pct_value(n, d, digits=2):
    return round(n / d * 100, digits) if d else 0.0


def ratio_text(n, d, digits=2):
    return f"{n}÷{d}={pct_value(n, d, digits):.{digits}f}%"


def band_for_achievement(ach):
    if ach < 85:
        return "红色预警"
    if ach < 100:
        return "黄色预警"
    if ach < 105:
        return "达标（关注）"
    return "达标"


def build_records():
    records = []
    for session_id, sku, exposure, clicks, orders, units, refund_amount in RECORD_ROWS:
        master = SKU_MASTER[sku]
        gmv = master["price"] * units
        ctr = clicks / exposure
        conv = orders / clicks
        refund_rate = refund_amount / gmv if gmv else 0
        ctr_r = round(ctr, 6)
        conv_r = round(conv, 6)
        rr_r = round(refund_rate, 6)

        traffic_status = "正常"
        if exposure >= 1000 and ctr_r < 0.04:
            traffic_status = "引流异常"
        elif exposure >= 1000 and 0.04 <= ctr_r < 0.045:
            traffic_status = "引流观测"

        conversion_status = "正常"
        sample_note = ""
        min_clicks = 80 if master["large"] else 100
        if clicks < min_clicks:
            conversion_status = "样本不足"
            sample_note = f"点击{clicks}<{min_clicks}，不按转化异常定论"
        elif master["large"]:
            if conv_r < 0.05:
                conversion_status = "转化异常-大件异常偏低"
            elif conv_r < 0.09:
                conversion_status = "转化异常-大件结构性偏低"
            elif conv_r < 0.10:
                conversion_status = "转化观测"
        else:
            if conv_r < 0.09:
                conversion_status = "转化异常-普通商品"
            elif conv_r < 0.10:
                conversion_status = "转化观测"

        quality_status = "正常"
        if refund_amount >= 100 and rr_r > 0.05:
            quality_status = "质量异常"
        elif (0.04 <= rr_r <= 0.05) or (rr_r > 0.05 and refund_amount < 100):
            quality_status = "质量观测"

        hit_rules = []
        hit_types = []
        if traffic_status == "引流异常":
            hit_rules.append("LC-004")
            hit_types.append("引流异常")
        if conversion_status == "转化异常-普通商品":
            hit_rules.append("LC-005")
            hit_types.append("转化异常")
        elif conversion_status == "转化异常-大件结构性偏低":
            hit_rules.append("LC-005+LC-007")
            hit_types.append("大件结构性偏低")
        elif conversion_status == "转化异常-大件异常偏低":
            hit_rules.append("LC-005+LC-007")
            hit_types.append("转化异常")
        if quality_status == "质量异常":
            hit_rules.append("LC-006")
            hit_types.append("质量异常")

        observations = []
        if traffic_status == "引流观测":
            observations.append("引流观测")
        if conversion_status == "转化观测":
            observations.append("转化观测")
        if quality_status == "质量观测":
            observations.append("质量观测")
        if conversion_status == "样本不足":
            observations.append("样本不足")

        res_fact = RESOURCE[(session_id, sku)]
        records.append({
            "session_id": session_id, "sku": sku, "exposure": exposure, "clicks": clicks,
            "orders": orders, "units": units, "refund_amount": refund_amount, "gmv": gmv,
            "ctr": ctr, "conversion": conv, "refund_rate": refund_rate,
            "traffic_status": traffic_status, "conversion_status": conversion_status,
            "quality_status": quality_status, "sample_note": sample_note,
            "hit_rules": hit_rules, "hit_types": hit_types, "observations": observations,
            **master, **res_fact,
        })
    return records


RECORDS = build_records()
assert len(RECORDS) == 36
assert len({(r["session_id"], r["sku"]) for r in RECORDS}) == 36
assert set(RESOURCE) == {(r["session_id"], r["sku"]) for r in RECORDS}
assert len(SKU_MASTER) == 17

# 场次汇总由商品明细重算，UV 与目标来自场次事实。
SESSION_SUMMARY = []
for s in SESSIONS:
    rows = [r for r in RECORDS if r["session_id"] == s["session_id"]]
    gmv = sum(r["gmv"] for r in rows)
    orders = sum(r["orders"] for r in rows)
    units = sum(r["units"] for r in rows)
    refund = sum(r["refund_amount"] for r in rows)
    gpm = gmv / s["uv"] * 1000
    ach = gpm / s["target_gpm"] * 100
    SESSION_SUMMARY.append({
        **s, "gmv": gmv, "orders": orders, "units": units, "refund_amount": refund,
        "gpm": gpm, "achievement": ach, "band": band_for_achievement(ach),
        "refund_rate": refund / gmv, "record_count": len(rows),
    })

TOTAL = {
    "gmv": sum(s["gmv"] for s in SESSION_SUMMARY),
    "orders": sum(s["orders"] for s in SESSION_SUMMARY),
    "units": sum(s["units"] for s in SESSION_SUMMARY),
    "refund_amount": sum(s["refund_amount"] for s in SESSION_SUMMARY),
    "uv": sum(s["uv"] for s in SESSION_SUMMARY),
    "records": len(RECORDS),
    "sessions": len(SESSION_SUMMARY),
}
TOTAL["gpm"] = TOTAL["gmv"] / TOTAL["uv"] * 1000
TOTAL["refund_rate"] = TOTAL["refund_amount"] / TOTAL["gmv"]


def aggregate(records, key):
    out = {}
    for r in records:
        k = r[key]
        a = out.setdefault(k, {"gmv": 0, "orders": 0, "units": 0, "exposure": 0, "clicks": 0, "refund_amount": 0, "rows": 0})
        a["gmv"] += r["gmv"]
        a["orders"] += r["orders"]
        a["units"] += r["units"]
        a["exposure"] += r["exposure"]
        a["clicks"] += r["clicks"]
        a["refund_amount"] += r["refund_amount"]
        a["rows"] += 1
    for a in out.values():
        a["ctr"] = a["clicks"] / a["exposure"] if a["exposure"] else 0
        a["conversion"] = a["orders"] / a["clicks"] if a["clicks"] else 0
        a["refund_rate"] = a["refund_amount"] / a["gmv"] if a["gmv"] else 0
        a["gmv_share"] = a["gmv"] / TOTAL["gmv"]
    return out


RECORDS_WITH_PLATFORM = []
for r in RECORDS:
    rr = dict(r)
    rr["platform"] = SESSION_BY_ID[r["session_id"]]["platform"]
    rr["session_type"] = SESSION_BY_ID[r["session_id"]]["session_type"]
    RECORDS_WITH_PLATFORM.append(rr)
CATEGORY_AGG = aggregate(RECORDS_WITH_PLATFORM, "cat")
PLATFORM_AGG = aggregate(RECORDS_WITH_PLATFORM, "platform")
TYPE_AGG = aggregate(RECORDS_WITH_PLATFORM, "session_type")
# 平台UV独立按场次重算，商品明细本身不含UV字段。
PLATFORM_UV = defaultdict(int)
for s in SESSION_SUMMARY:
    PLATFORM_UV[s["platform"]] += s["uv"]
for k, a in PLATFORM_AGG.items():
    a["uv"] = PLATFORM_UV[k]
    a["gpm"] = a["gmv"] / a["uv"] * 1000

def classify_anomalies():
    rows = []
    rule_order = {"LC-006": 1, "LC-005": 2, "LC-005+LC-007": 2, "LC-004": 3}
    for r in RECORDS:
        base = {
            "session_id": r["session_id"], "platform": SESSION_BY_ID[r["session_id"]]["platform"],
            "sku": r["sku"], "product": r["product"], "cat": r["cat"],
            "resource": f"第{r['shelf_order']}位/{r['resource_slot']}/首讲{r['first_explain_min']}分钟/讲解{r['explain_minutes']}分钟×{r['explain_rounds']}轮",
        }
        if r["traffic_status"] == "引流异常":
            rows.append({**base, "rule": "LC-004", "type": "引流异常", "priority": "P2",
                         "metric": f"CTR={r['clicks']}÷{r['exposure']}={pct_value(r['clicks'], r['exposure']):.2f}%",
                         "evidence": "曝光≥1,000且CTR<4.0%；资源位偏尾部或首讲过晚",
                         "action": "前置上架顺序，优化商品卡主图与首屏卖点，增加口播轮次"})
        if r["conversion_status"] == "转化异常-普通商品":
            rows.append({**base, "rule": "LC-005", "type": "转化异常", "priority": "P1",
                         "metric": f"转化率={r['orders']}÷{r['clicks']}={pct_value(r['orders'], r['clicks']):.2f}%",
                         "evidence": "点击≥100且转化率<9.0%；非大件商品",
                         "action": "核查券后价口播、价格锚点、核心演示与详情页一致性"})
        elif r["conversion_status"] == "转化异常-大件结构性偏低":
            rows.append({**base, "rule": "LC-005+LC-007", "type": "转化异常-大件结构性偏低", "priority": "P1",
                         "metric": f"转化率={r['orders']}÷{r['clicks']}={pct_value(r['orders'], r['clicks']):.2f}%",
                         "evidence": "直播价≥800元、点击≥80且转化率处于5.0%~9.0%大件结构区间",
                         "action": "建立大件独立基线，强化安装/安全/分期/售后背书，不按耗材口径直接淘汰"})
        elif r["conversion_status"] == "转化异常-大件异常偏低":
            rows.append({**base, "rule": "LC-005+LC-007", "type": "转化异常", "priority": "P1",
                         "metric": f"转化率={r['orders']}÷{r['clicks']}={pct_value(r['orders'], r['clicks']):.2f}%",
                         "evidence": "大件转化率低于5.0%结构下限",
                         "action": "立即复核价格、库存、讲解和信任背书"})
        if r["quality_status"] == "质量异常":
            rows.append({**base, "rule": "LC-006", "type": "质量异常", "priority": "P0",
                         "metric": f"退款率={r['refund_amount']}÷{r['gmv']}={pct_value(r['refund_amount'], r['gmv']):.2f}%",
                         "evidence": "退款率>5.0%且退款金额≥100元",
                         "action": "拉取退款原因分布与批次号，反馈商品中心/供应链；原因未澄清前不扩大投放"})
    rows.sort(key=lambda x: (x["session_id"], rule_order.get(x["rule"], 9), x["sku"], x["type"]))
    return rows


ANOMALIES = classify_anomalies()
OBJECT_HITS = defaultdict(list)
for a in ANOMALIES:
    OBJECT_HITS[(a["session_id"], a["sku"])].append(a["type"])
MULTI_HIT_OBJECTS = {k: v for k, v in OBJECT_HITS.items() if len(v) > 1}

OBSERVATIONS = []
for r in RECORDS:
    base = {"session_id": r["session_id"], "sku": r["sku"], "product": r["product"]}
    if r["traffic_status"] == "引流观测":
        OBSERVATIONS.append({**base, "kind": "引流观测", "metric": f"CTR={r['clicks']}÷{r['exposure']}={pct_value(r['clicks'], r['exposure']):.2f}%", "action": "下同类型场次复测商品卡与上架顺序"})
    if r["conversion_status"] == "转化观测":
        OBSERVATIONS.append({**base, "kind": "转化观测", "metric": f"转化率={r['orders']}÷{r['clicks']}={pct_value(r['orders'], r['clicks']):.2f}%", "action": "观察券后价与演示动作，暂不定异常"})
    if r["quality_status"] == "质量观测":
        OBSERVATIONS.append({**base, "kind": "质量观测", "metric": f"退款率={r['refund_amount']}÷{r['gmv']}={pct_value(r['refund_amount'], r['gmv']):.2f}%", "action": "跟踪退款原因，暂不触发商品中心工单"})
    if r["conversion_status"] == "样本不足":
        OBSERVATIONS.append({**base, "kind": "样本不足", "metric": f"点击{r['clicks']}次，转化率={pct_value(r['orders'], r['clicks']):.2f}%", "action": "样本不足，不按转化异常定论；下同类型场次复测"})

# ------------------------- xlsx输出助手 -------------------------
def write_sheet(ws, title, headers, rows, widths, freeze="A3"):
    ncol = len(headers)
    write_title(ws, title, ncol)
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, ncol)
    for r_i, row in enumerate(rows, 3):
        for c_i, value in enumerate(row, 1):
            ws.cell(row=r_i, column=c_i, value=value)
    autowidth(ws, widths)
    wrap_all(ws, 2)
    ws.freeze_panes = freeze


def fmt_money(x):
    return f"{x:,.0f}元"


def fmt_pct(x, digits=2):
    return f"{x * 100:.{digits}f}%"


def session_name(session_id):
    s = SESSION_BY_ID[session_id]
    return f"{s['platform']}{s['session_type']}"

# ------------------------- 附件01：场次汇总 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场次汇总"
rows = []
for s in SESSION_SUMMARY:
    rows.append([s["session_id"], BIZ_DATE, s["platform"], s["session_type"], s["start"], s["end"], s["uv"], s["gmv"], s["orders"], s["units"], s["refund_amount"], CURRENCY, "GMV未扣退款；UV为累计进房人次"])
write_sheet(ws, "棉朵BloomBaby日常日播场次汇总（2026-11-24）", ["场次ID", "日期", "平台", "场次类型", "开播", "结束", "累计进房UV", "GMV", "订单数", "销售件数", "退款金额", "币种", "口径备注"], rows, [20, 12, 10, 10, 9, 9, 13, 12, 10, 10, 12, 8, 34])
ws = wb.create_sheet("场次类型说明")
write_sheet(ws, "日常日播场次类型说明", ["场次类型", "业务含义", "本日场次"], [
    ["早场", "家庭晨间浏览与通勤前碎片流量，耗材与低客单加购为主", "抖音早场、天猫早场"],
    ["午场", "午间碎片化流量，曝光盘子较大但停留较短", "快手午场"],
    ["晚场", "全天核心成交时段，高客单与大件讲解资源集中", "抖音晚场、天猫晚场、快手晚场"],
], [12, 70, 40])
ws = wb.create_sheet("字段口径")
write_sheet(ws, "附件01字段口径", ["字段", "口径"], [
    ["累计进房UV", "场次内累计进入直播间人次，非去重用户，不用平均在线或峰值在线替代"],
    ["GMV", "直播商品成交金额，未扣退款，人民币口径"],
    ["订单数/销售件数", "订单数为支付订单数，销售件数为商品件数；多单多件时件数可大于订单数"],
    ["退款金额", "本场次截至报告基准时已发生退款金额，人民币口径"],
], [18, 100])
wb.save(os.path.join(ATT, "附件01_日常日播场次汇总.xlsx"))

# ------------------------- 附件02：商品转化明细 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品转化明细"
rows = []
for r in RECORDS:
    rows.append([r["session_id"], r["sku"], r["exposure"], r["clicks"], r["orders"], r["units"], r["gmv"], r["refund_amount"], CURRENCY])
write_sheet(ws, "直播商品转化明细（36条商品×场次记录）", ["场次ID", "SKU", "商品卡曝光", "商品卡点击", "订单数", "销售件数", "GMV", "退款金额", "币种"], rows, [20, 14, 12, 12, 9, 10, 10, 10, 8])
ws = wb.create_sheet("字段口径")
write_sheet(ws, "附件02字段口径", ["字段", "口径"], [
    ["商品卡曝光", "商品卡在直播间内被展示的人次"],
    ["商品卡点击", "用户点击商品卡进入商品详情或下单链路的人次"],
    ["订单数", "该SKU在该场次产生的支付订单数"],
    ["销售件数", "该SKU在该场次成交的商品件数"],
    ["GMV", "SKU成交金额，未扣退款；可由SKU直播价×销售件数复算"],
    ["退款金额", "截至报告基准时已发生退款金额，不作退款原因预设"],
], [18, 100])
ws = wb.create_sheet("记录完整性")
rows = []
for s in SESSION_SUMMARY:
    rows.append([s["session_id"], s["record_count"], s["gmv"], s["orders"], s["units"], s["refund_amount"], "与附件01场次汇总一致"])
write_sheet(ws, "记录完整性校验", ["场次ID", "商品记录数", "GMV合计", "订单合计", "件数合计", "退款合计", "校验结果"], rows, [20, 12, 12, 10, 10, 10, 30])
wb.save(os.path.join(ATT, "附件02_直播商品转化明细.xlsx"))

# ------------------------- 附件03：SKU档案与大件判定线 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU档案"
rows = []
for sku in sorted(SKU_MASTER):
    m = SKU_MASTER[sku]
    rows.append([sku, m["product"], m["cat"], m["list_price"], m["price"], "是" if m["large"] else "否", m["note"]])
write_sheet(ws, "SKU档案与直播价", ["SKU", "商品名称", "品类", "日常标价", "直播价", "大件标记", "商品备注"], rows, [14, 26, 14, 10, 10, 10, 50])
ws = wb.create_sheet("大件判定线")
write_sheet(ws, "大件判定线与适用边界", ["规则", "内容"], [
    ["大件价格线", "直播价≥800元判定为大件；本批仅BB-1000与CS-200命中"],
    ["准大件边界", "CM-90直播价699元，虽客单较高但未达800元，不按大件结构性偏低处理"],
    ["大件转化样本线", "大件点击≥80次才进行转化结构判定；低于80次列样本不足"],
    ["结构区间", "大件转化率5.0%~9.0%为大件结构性偏低；低于5.0%仍按转化异常处理"],
    ["质量独立", "大件结构性偏低不豁免质量异常；退款率命中LC-006时仍按质量异常处置"],
], [18, 100])
ws = wb.create_sheet("品类映射")
cat_rows = []
for cat in sorted({m["cat"] for m in SKU_MASTER.values()}):
    skus = [sku for sku, m in sorted(SKU_MASTER.items()) if m["cat"] == cat]
    cat_rows.append([cat, "、".join(skus), len(skus)])
write_sheet(ws, "品类与SKU映射", ["品类", "SKU", "SKU数"], cat_rows, [16, 72, 8])
wb.save(os.path.join(ATT, "附件03_SKU档案与大件判定线.xlsx"))

# ------------------------- 附件04：监控规则 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则总表"
rules = [
    ["LC-001", "指标公式", "CTR=商品卡点击÷商品卡曝光；商品转化率=订单数÷商品卡点击次数；退款率=退款金额÷GMV；GPM=GMV÷累计进房UV×1000"],
    ["LC-002", "数据口径", "GMV未扣退款；全部人民币本币计价；分母不得混用UV、曝光、点击、订单"],
    ["LC-003", "场次GPM分档", "按平台×场次类型目标判定；达成率<85%红色，85%≤达成率<100%黄色，≥100%达标，100%≤达成率<105%列关注"],
    ["LC-004", "引流异常", "商品卡曝光≥1,000且CTR<4.0%；CTR在4.0%~4.5%（含4.0，不含4.5）为引流观测"],
    ["LC-005", "转化异常", "普通商品点击≥100且转化率<9.0%；9.0%~10.0%（含9.0，不含10.0）为转化观测；点击不足100列样本不足"],
    ["LC-006", "质量异常", "商品退款率>5.0%且退款金额≥100元；4.0%~5.0%（含边界）为质量观测；场次退款率>4.0%为场次质量关注"],
    ["LC-007", "大件结构性偏低", "直播价≥800元为大件；点击≥80且转化率5.0%~9.0%列大件结构性偏低；低于5.0%仍按转化异常"],
    ["LC-008", "样本不足与观测", "点击样本不足不按转化异常定论；观测项必须单列，不计入异常命中"],
    ["LC-009", "输出要求", "输出场次GPM、商品明细判定、异常清单、观测与样本不足、结构观察、处置建议和口径说明，全部数值保留复算式"],
]
write_sheet(ws, "商品转化监控规则LC-001~009", ["规则编号", "规则名称", "规则内容"], rules, [10, 20, 110])
ws = wb.create_sheet("GPM目标矩阵")
write_sheet(ws, "平台×场次类型GPM目标（元/千次观看）", ["平台", "早场", "午场", "晚场"], [
    ["抖音", 750, 800, 1000],
    ["天猫", 700, 750, 900],
    ["快手", 620, 650, 800],
], [12, 10, 10, 10])
ws = wb.create_sheet("商品阈值表")
write_sheet(ws, "商品级阈值与边界", ["维度", "样本门槛", "异常阈值", "观测/边界", "处置语义"], [
    ["引流", "曝光≥1,000", "CTR<4.0%", "4.0%≤CTR<4.5%", "商品卡、上架顺序、口播前置"],
    ["普通商品转化", "点击≥100", "转化率<9.0%", "9.0%≤转化率<10.0%", "价格锚点、演示、详情一致性"],
    ["大件转化", "直播价≥800且点击≥80", "转化率<5.0%", "5.0%~9.0%为结构性偏低", "独立大件基准与信任背书"],
    ["商品质量", "退款金额≥100", "退款率>5.0%", "4.0%≤退款率≤5.0%", "退款原因、批次、供应链反馈"],
    ["场次质量", "全场GMV>0", "退款率>4.0%列关注", "≤4.0%不列场次关注", "场次维度质量复盘"],
], [16, 20, 24, 28, 46])
ws = wb.create_sheet("输出要求")
write_sheet(ws, "监控报告输出要求", ["模块", "必须内容"], [
    ["场次GPM达成", "每场GMV、UV、GPM、目标、达成率、判定、场次退款率"],
    ["商品转化明细判定", "36条SKU×场次记录的CTR、转化率、退款率、规则命中、状态"],
    ["异常清单", "规则编号、对象、关键数值、异常类型、资源位/讲解证据、处置建议"],
    ["观测与样本不足", "引流/转化/质量观测与点击样本不足单列，不并入异常"],
    ["结构与建议", "平台、场次类型、品类结构与下一轮排品动作"],
], [20, 100])
wb.save(os.path.join(ATT, "附件04_商品转化监控规则与判定口径.xlsx"))

# ------------------------- 附件05：排品资源 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "排品资源明细"
rows = []
for r in RECORDS:
    rows.append([r["session_id"], r["sku"], r["shelf_order"], r["first_explain_min"], r["explain_minutes"], r["explain_rounds"], r["resource_slot"], r["product_role"], r["stock_status"], r["price_anchor_action"]])
write_sheet(ws, "排品讲解与资源位明细（36条）", ["场次ID", "SKU", "上架顺序", "首次讲解分钟", "讲解时长分钟", "讲解轮次", "资源位", "商品角色", "库存状态", "价格锚点动作"], rows, [20, 14, 10, 13, 12, 10, 14, 16, 12, 34])
ws = wb.create_sheet("资源位口径")
write_sheet(ws, "资源位与动作口径", ["字段", "口径"], [
    ["上架顺序", "购物车/讲解排品顺序，1为最前"],
    ["首次讲解分钟", "开播后到首次完整讲解该SKU的分钟数"],
    ["讲解时长分钟", "该SKU全天累计有效讲解时长"],
    ["讲解轮次", "完整口播讲解轮次，不含一句带过"],
    ["资源位", "前排主推位/中腰资源位/尾部资源位/大件专属位"],
    ["价格锚点动作", "直播中实际执行的券后价、折算价、演示或背书动作"],
], [18, 100])
ws = wb.create_sheet("节奏基线")
write_sheet(ws, "日播排品节奏基线", ["商品角色", "建议位置", "建议讲解", "异常排查重点"], [
    ["引流爆款", "前1~2位", "开场10分钟内首讲，全天≥3轮", "CTR与库存"],
    ["走量耗材", "前2~3位", "全天≥2轮，强调组合折算价", "CTR、转化率与复购话术"],
    ["利润补充款", "中腰资源位", "全天≥2轮，绑定场景卖点", "价格锚点与详情一致性"],
    ["低客单补充款", "中腰或尾部", "至少1轮完整讲解", "尾部资源位是否导致CTR异常"],
    ["大件GMV款", "大件专属位", "高意向时段深讲≥10分钟，≥2轮", "大件转化基准、安装/安全/售后背书"],
], [16, 18, 46, 50])
wb.save(os.path.join(ATT, "附件05_排品讲解与资源位明细.xlsx"))

# ------------------------- 交付物 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
anom_type_counts = Counter(a["type"] for a in ANOMALIES)
obs_counts = Counter(o["kind"] for o in OBSERVATIONS)
summary_rows = [
    ["监控范围", f"{BIZ_DATE}日常日播{len(SESSION_SUMMARY)}场、商品×场次记录{len(RECORDS)}条", "附件01/02"],
    ["场次GPM", "达标3场（含1场达标关注）、黄色预警2场、红色预警1场；天猫晚场为关注场次", "场次GPM达成"],
    ["商品异常", f"异常命中{len(ANOMALIES)}条：引流异常{anom_type_counts['引流异常']}、转化异常{anom_type_counts['转化异常']}、大件结构性偏低{anom_type_counts['转化异常-大件结构性偏低']}、质量异常{anom_type_counts['质量异常']}；涉及{len(OBJECT_HITS)}个对象", "异常清单"],
    ["双重命中", f"{len(MULTI_HIT_OBJECTS)}个对象存在双重命中：" + "；".join(f"{k[0]}/{k[1]}" for k in MULTI_HIT_OBJECTS), "异常清单"],
    ["观测与样本不足", f"观测/样本记录{len(OBSERVATIONS)}条：引流观测{obs_counts['引流观测']}、转化观测{obs_counts['转化观测']}、质量观测{obs_counts['质量观测']}、样本不足{obs_counts['样本不足']}", "观测与样本不足"],
    ["全日汇总", f"GMV{TOTAL['gmv']:,}元、订单{TOTAL['orders']}单、件数{TOTAL['units']}件、UV{TOTAL['uv']:,}、退款{TOTAL['refund_amount']:,}元；整体GPM{TOTAL['gpm']:.1f}、退款率{fmt_pct(TOTAL['refund_rate'])}", "汇总指标复算"],
    ["平台观察", f"抖音GMV{PLATFORM_AGG['抖音']['gmv']:,}元/GPM{PLATFORM_AGG['抖音']['gpm']:.1f}；天猫GMV{PLATFORM_AGG['天猫']['gmv']:,}元/GPM{PLATFORM_AGG['天猫']['gpm']:.1f}；快手GMV{PLATFORM_AGG['快手']['gmv']:,}元/GPM{PLATFORM_AGG['快手']['gpm']:.1f}且退款率{fmt_pct(PLATFORM_AGG['快手']['refund_rate'])}最高", "汇总指标复算"],
    ["品类观察", f"出行大件GMV{CATEGORY_AGG['出行大件']['gmv']:,}元占{fmt_pct(CATEGORY_AGG['出行大件']['gmv_share'],1)}、转化率{fmt_pct(CATEGORY_AGG['出行大件']['conversion'])}；纸尿裤耗材GMV{CATEGORY_AGG['纸尿裤耗材']['gmv']:,}元占{fmt_pct(CATEGORY_AGG['纸尿裤耗材']['gmv_share'],1)}、转化率{fmt_pct(CATEGORY_AGG['纸尿裤耗材']['conversion'])}", "品类结构分析"],
]
write_sheet(ws, "棉朵BloomBaby日常日播商品转化监控报告——结论摘要", ["项目", "结果", "复算位置"], summary_rows, [18, 110, 22])

ws = wb.create_sheet("场次GPM达成")
rows = []
for s in SESSION_SUMMARY:
    rows.append([
        s["session_id"], s["platform"], s["session_type"], f"{s['start']}~{s['end']}", s["gmv"], s["uv"],
        round(s["gpm"], 1), s["target_gpm"], f"{s['achievement']:.1f}%", s["band"],
        fmt_pct(s["refund_rate"]), "场次质量关注" if s["refund_rate"] > 0.04 else "-",
        f"{s['gmv']}÷{s['uv']}×1000={s['gpm']:.1f}",
    ])
write_sheet(ws, "6场GPM复算与分档判定", ["场次ID", "平台", "类型", "时间", "GMV", "UV", "GPM", "目标GPM", "达成率", "预警档", "场次退款率", "质量关注", "GPM复算式"], rows, [20, 9, 9, 12, 11, 10, 9, 10, 10, 13, 12, 14, 30])

ws = wb.create_sheet("商品转化明细判定")
rows = []
for r in RECORDS:
    rows.append([
        r["session_id"], SESSION_BY_ID[r["session_id"]]["platform"], r["sku"], r["product"], r["cat"],
        r["exposure"], r["clicks"], r["orders"], r["units"], r["gmv"], r["refund_amount"],
        fmt_pct(r["ctr"]), fmt_pct(r["conversion"]), fmt_pct(r["refund_rate"]),
        f"{r['clicks']}÷{r['exposure']}", f"{r['orders']}÷{r['clicks']}", f"{r['refund_amount']}÷{r['gmv']}",
        r["traffic_status"], r["conversion_status"], r["quality_status"], "、".join(r["hit_rules"]) or "-", "、".join(r["observations"]) or "-",
    ])
write_sheet(ws, "36条商品转化明细判定", ["场次ID", "平台", "SKU", "商品", "品类", "曝光", "点击", "订单", "件数", "GMV", "退款", "CTR", "转化率", "退款率", "CTR复算", "转化复算", "退款复算", "引流判定", "转化判定", "质量判定", "命中规则", "观测/样本"], rows, [20, 9, 14, 24, 13, 9, 9, 8, 8, 10, 9, 9, 9, 9, 14, 13, 14, 12, 22, 12, 18, 28])

ws = wb.create_sheet("异常清单")
rows = []
for i, a in enumerate(ANOMALIES, 1):
    rows.append([i, a["priority"], a["rule"], a["type"], a["session_id"], a["platform"], a["sku"], a["product"], a["cat"], a["metric"], a["evidence"], a["resource"], a["action"]])
write_sheet(ws, "商品级异常清单（16条命中）", ["序号", "优先级", "规则", "异常类型", "场次ID", "平台", "SKU", "商品", "品类", "关键数值", "判定证据", "资源位/讲解证据", "处置建议"], rows, [7, 8, 14, 24, 20, 9, 14, 24, 13, 34, 52, 52, 62])

ws = wb.create_sheet("观测与样本不足")
rows = []
for i, o in enumerate(OBSERVATIONS, 1):
    rows.append([i, o["kind"], o["session_id"], o["sku"], o["product"], o["metric"], o["action"]])
write_sheet(ws, "边界观测与样本不足清单", ["序号", "类型", "场次ID", "SKU", "商品", "关键数值", "后续动作"], rows, [7, 12, 20, 14, 24, 38, 62])

ws = wb.create_sheet("品类结构分析")
rows = []
for cat, a in sorted(CATEGORY_AGG.items(), key=lambda kv: -kv[1]["gmv"]):
    rows.append([cat, a["rows"], a["gmv"], fmt_pct(a["gmv_share"], 1), a["exposure"], a["clicks"], fmt_pct(a["ctr"]), a["orders"], fmt_pct(a["conversion"]), a["refund_amount"], fmt_pct(a["refund_rate"])])
write_sheet(ws, "品类结构分析（按GMV降序）", ["品类", "记录数", "GMV", "GMV占比", "曝光", "点击", "CTR", "订单", "转化率", "退款", "退款率"], rows, [16, 9, 12, 10, 10, 10, 9, 9, 10, 10, 10])

ws = wb.create_sheet("排品处置建议")
rows = []
seen_objects = set()
for a in ANOMALIES:
    key = (a["session_id"], a["sku"])
    if key in seen_objects:
        continue
    seen_objects.add(key)
    r = next(x for x in RECORDS if x["session_id"] == key[0] and x["sku"] == key[1])
    types = "、".join(OBJECT_HITS[key])
    if "质量异常" in types:
        next_step = "质量原因未澄清前不扩大投放；同步拉退款原因、批次号和客服标签"
    elif "引流异常" in types:
        next_step = "下同类型场前置到前4位，重拍商品卡首图，补足2轮以上口播"
    elif "大件结构性偏低" in types:
        next_step = "保留大件专属位，增加安装/安全/分期/售后背书并建立大件基准"
    else:
        next_step = "核查券后价、价格锚点、演示动作和详情页一致性"
    rows.append([a["session_id"], a["platform"], a["sku"], a["product"], types, a["resource"], r["price_anchor_action"], next_step])
write_sheet(ws, "异常对象排品处置建议（按对象去重）", ["场次ID", "平台", "SKU", "商品", "命中类型", "当前资源事实", "当前价格锚点动作", "下一轮动作"], rows, [20, 9, 14, 24, 30, 54, 34, 68])

ws = wb.create_sheet("汇总指标复算")
rows = [
    ["全日合计", TOTAL["gmv"], TOTAL["orders"], TOTAL["units"], TOTAL["uv"], TOTAL["refund_amount"], round(TOTAL["gpm"], 1), fmt_pct(TOTAL["refund_rate"]), f"{TOTAL['gmv']}÷{TOTAL['uv']}×1000={TOTAL['gpm']:.1f}"],
]
for platform in ["抖音", "天猫", "快手"]:
    a = PLATFORM_AGG[platform]
    rows.append([f"平台-{platform}", a["gmv"], a["orders"], a["units"], a["uv"], a["refund_amount"], round(a["gpm"], 1), fmt_pct(a["refund_rate"]), f"{a['gmv']}÷{a['uv']}×1000={a['gpm']:.1f}"])
for typ in ["早场", "午场", "晚场"]:
    a = TYPE_AGG[typ]
    uv = sum(s["uv"] for s in SESSION_SUMMARY if s["session_type"] == typ)
    gpm = a["gmv"] / uv * 1000
    rows.append([f"场次类型-{typ}", a["gmv"], a["orders"], a["units"], uv, a["refund_amount"], round(gpm, 1), fmt_pct(a["refund_rate"]), f"{a['gmv']}÷{uv}×1000={gpm:.1f}"])
write_sheet(ws, "全日/平台/场次类型汇总复算", ["维度", "GMV", "订单", "件数", "UV", "退款", "GPM", "退款率", "GPM复算式"], rows, [18, 12, 9, 9, 10, 10, 9, 10, 34])

ws = wb.create_sheet("口径说明")
write_sheet(ws, "口径说明与复算索引", ["项目", "说明"], [
    ["GPM", "GPM=GMV÷累计进房UV×1000；不得用平均在线或峰值在线替代分母"],
    ["CTR", "CTR=商品卡点击÷商品卡曝光；用于判断引流效率"],
    ["商品转化率", "商品转化率=订单数÷商品卡点击次数；与场次观看→下单转化率不同"],
    ["退款率", "退款率=退款金额÷GMV；GMV未扣退款；商品级与场次级阈值不同"],
    ["大件结构性偏低", "直播价≥800元且点击≥80、转化率5.0%~9.0%；该分类不豁免质量异常"],
    ["样本不足", "普通商品点击<100、大件点击<80时不按转化异常定论，仅列复测"],
    ["资源位证据", "排品处置建议引用附件05上架顺序、首次讲解分钟、讲解时长、轮次、资源位和价格锚点动作"],
    ["边界", "本报告不覆盖在线流量曲线、内容合规与直播异常事件；退款原因未在附件中展开，质量异常需进一步下钻"],
], [20, 110])
wb.save(os.path.join(DEL, "棉朵BloomBaby日常日播商品转化监控报告.xlsx"))

# ------------------------- stats.json -------------------------
session_stats = {}
for s in SESSION_SUMMARY:
    session_stats[s["session_id"]] = {
        "platform": s["platform"], "type": s["session_type"], "uv": s["uv"], "gmv": s["gmv"],
        "orders": s["orders"], "units": s["units"], "refund_amount": s["refund_amount"],
        "gpm": round(s["gpm"], 1), "target_gpm": s["target_gpm"], "achievement_pct": round(s["achievement"], 1),
        "band": s["band"], "refund_rate_pct": round(s["refund_rate"] * 100, 2),
    }

anomaly_lists = defaultdict(list)
for a in ANOMALIES:
    anomaly_lists[a["type"]].append({"session": a["session_id"], "sku": a["sku"], "metric": a["metric"], "rule": a["rule"]})
obs_lists = defaultdict(list)
for o in OBSERVATIONS:
    obs_lists[o["kind"]].append({"session": o["session_id"], "sku": o["sku"], "metric": o["metric"]})

stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 2026-11-24 日常日播商品转化监控：GPM分档+引流/转化/质量异常分类",
    "biz_date": BIZ_DATE,
    "report_date": REPORT_DATE,
    "sessions": len(SESSION_SUMMARY),
    "records": len(RECORDS),
    "sku_count": len(SKU_MASTER),
    "session_stats": session_stats,
    "gpm_band_counts": dict(Counter(s["band"] for s in SESSION_SUMMARY)),
    "quality_attention_sessions": [s["session_id"] for s in SESSION_SUMMARY if s["refund_rate"] > 0.04],
    "totals": {
        "gmv": TOTAL["gmv"], "orders": TOTAL["orders"], "units": TOTAL["units"],
        "uv": TOTAL["uv"], "refund_amount": TOTAL["refund_amount"],
        "gpm": round(TOTAL["gpm"], 1), "refund_rate_pct": round(TOTAL["refund_rate"] * 100, 2),
    },
    "anomaly_hit_total": len(ANOMALIES),
    "anomaly_type_counts": dict(anom_type_counts),
    "anomaly_lists": dict(anomaly_lists),
    "anomaly_object_count": len(OBJECT_HITS),
    "multi_hit_object_count": len(MULTI_HIT_OBJECTS),
    "multi_hit_objects": {f"{k[0]}/{k[1]}": v for k, v in MULTI_HIT_OBJECTS.items()},
    "observation_counts": dict(obs_counts),
    "observation_lists": dict(obs_lists),
    "sample_insufficient_count": obs_counts["样本不足"],
    "platform_summary": {
        k: {"gmv": a["gmv"], "uv": a["uv"], "gpm": round(a["gpm"], 1), "orders": a["orders"], "refund_amount": a["refund_amount"], "refund_rate_pct": round(a["refund_rate"] * 100, 2), "gmv_share_pct": round(a["gmv_share"] * 100, 1)}
        for k, a in PLATFORM_AGG.items()
    },
    "category_summary": {
        k: {"gmv": a["gmv"], "gmv_share_pct": round(a["gmv_share"] * 100, 1), "orders": a["orders"], "clicks": a["clicks"], "conversion_pct": round(a["conversion"] * 100, 2), "refund_rate_pct": round(a["refund_rate"] * 100, 2)}
        for k, a in CATEGORY_AGG.items()
    },
    "metric_examples": {
        "SC-250抖音晚场CTR": "70÷2200=3.18%",
        "IF-800-2天猫早场转化率": "14÷170=8.24%",
        "BB-1000快手晚场退款率": "800÷10392=7.70%",
        "抖音晚场GPM": "34108÷42000×1000=812.1",
    },
    "generated_files": {
        "attachments": sorted(os.listdir(ATT)),
        "deliverables": sorted(os.listdir(DEL)),
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: sessions={len(SESSION_SUMMARY)} records={len(RECORDS)} gmv={TOTAL['gmv']} orders={TOTAL['orders']} uv={TOTAL['uv']} anomalies={len(ANOMALIES)} bands={stats['gpm_band_counts']} obs={dict(obs_counts)}")
