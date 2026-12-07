#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037458020896553 客户体验洞察工作流 > 计算客户体验指标（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年1月月度全渠道 CX 指标核算（客服工单时效 / NPS / CSAT /
      履约与退货），分渠道分层 + 环比2025-12 + 同比2025-01。
口径要点：统计窗口=UTC自然月；附件时间戳均为渠道本地时间，须按渠道时区表换算UTC归属；
      MELI履约时效原生单位=天须×24换算小时；NPS/CSAT按调查期归属并去重；
      退货按申请日期归属、按订单号去重、退款按币种×汇率折CNY。
产出：attachments 5份xlsx + deliverables 1份多Sheet公式工作簿 + tmp/stats.json。
      全部关键数字由明细自下而上重算，random.Random 固定种子可复现。
"""
import json
import math
import os
import random
import sys
from datetime import datetime, timedelta, timezone

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037458020896553"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

SEED = 20260105
rng = random.Random(SEED)
UTC = timezone.utc
EXPORT_ASOF = datetime(2026, 2, 5, 0, 0, tzinfo=UTC)  # 工单导出/滞留超时判定基准时

# ==================== 1. 渠道与期间定义 ====================
# (code, name, tz_offset_h, sla_frt_h, sla_res_h, ccy, share, frt_med_h, res_med_h,
#  deliv_med_h, aov, promise_days, fulfill_unit)
CHANNELS = [
    ("AMZ-US", "Amazon US", -8, 12, 48, "USD", 0.150, 4.5, 22.0, 96.0, 68.0, 5, "小时"),
    ("AMZ-EU", "Amazon EU", 1, 12, 48, "EUR", 0.100, 5.0, 25.0, 120.0, 62.0, 7, "小时"),
    ("AMZ-JP", "Amazon JP", 9, 8, 36, "JPY", 0.060, 3.8, 20.0, 108.0, 7800.0, 6, "小时"),
    ("TK-US", "TikTok Shop US", -8, 8, 24, "USD", 0.090, 3.5, 14.0, 60.0, 42.0, 4, "小时"),
    ("TK-UK", "TikTok Shop UK", 0, 8, 24, "GBP", 0.040, 4.0, 15.0, 72.0, 36.0, 5, "小时"),
    ("SHOP", "Shopify 独立站", 0, 8, 36, "USD", 0.050, 5.5, 19.0, 108.0, 88.0, 6, "小时"),
    ("MELI-MX", "Mercado Libre MX", -6, 12, 72, "MXN", 0.030, 8.0, 46.0, 144.0, 1150.0, 9, "天"),
    ("TMALL", "天猫官方旗舰店", 8, 4, 24, "CNY", 0.200, 2.0, 11.0, 30.0, 329.0, 3, "小时"),
    ("JD", "京东自营/POP", 8, 4, 24, "CNY", 0.150, 2.2, 12.0, 34.0, 356.0, 3, "小时"),
    ("WX", "微信小程序私域", 8, 3, 12, "CNY", 0.100, 1.2, 7.0, 20.0, 289.0, 2, "小时"),
    ("O2O", "O2O即时零售", 8, 3, 12, "CNY", 0.030, 1.0, 5.0, 10.0, 95.0, 1, "小时"),
]
CH_MAP = {c[0]: dict(zip(
    ["code", "name", "tz", "sla_frt", "sla_res", "ccy", "share", "frt_med", "res_med",
     "deliv_med", "aov", "promise_days", "fulfill_unit"], c)) for c in CHANNELS}
assert abs(sum(c[6] for c in CHANNELS) - 1.0) < 1e-9

# 期间：UTC自然月；顺序=同比基期、环比基期、本期
PERIODS = [
    {"key": "2025-01", "label": "2025年1月", "kind": "同比基期",
     "start": datetime(2025, 1, 1, tzinfo=UTC), "end": datetime(2025, 2, 1, tzinfo=UTC),
     "frt_mul": 1.00, "res_mul": 1.00},
    {"key": "2025-12", "label": "2025年12月", "kind": "环比基期",
     "start": datetime(2025, 12, 1, tzinfo=UTC), "end": datetime(2026, 1, 1, tzinfo=UTC),
     "frt_mul": 1.05, "res_mul": 1.07},
    {"key": "2026-01", "label": "2026年1月", "kind": "本期",
     "start": datetime(2026, 1, 1, tzinfo=UTC), "end": datetime(2026, 2, 1, tzinfo=UTC),
     "frt_mul": 1.12, "res_mul": 1.15},
]
PERIOD_MAP = {p["key"]: p for p in PERIODS}
PERIOD_ORDER = ["2025-01", "2025-12", "2026-01"]

TICKET_RAW = {"2025-01": 2650, "2025-12": 3050, "2026-01": 3400}
ORDER_N = {"2025-01": 7200, "2025-12": 7900, "2026-01": 8400}
RETURN_N = {"2025-01": 430, "2025-12": 470, "2026-01": 540}
NPS_N = {"2025-01": 720, "2025-12": 780, "2026-01": 810}
CSAT_TICKET_N = 480   # 工单结案回访/期
CSAT_DELIV_N = 270    # 妥投回访/期

CATEGORIES = ["物流配送", "商品质量", "尺码描述", "退款售后", "活动咨询", "投诉建议", "其他咨询"]
CAT_W = {
    "2025-01": [0.24, 0.16, 0.10, 0.18, 0.14, 0.09, 0.09],
    "2025-12": [0.30, 0.15, 0.08, 0.14, 0.12, 0.10, 0.11],
    "2026-01": [0.22, 0.17, 0.09, 0.24, 0.07, 0.13, 0.08],
}
for v in CAT_W.values():
    assert abs(sum(v) - 1) < 1e-9

FX = {"USD": 7.10, "EUR": 7.80, "JPY": 0.048, "GBP": 9.30, "MXN": 0.41, "CNY": 1.0}


def utc(y, m, d, hh=0, mm=0):
    return datetime(y, m, d, hh, mm, tzinfo=UTC)


def to_local(dt_utc, tz_h):
    return dt_utc + timedelta(hours=tz_h)


def fmt_local(dt_utc, tz_h, with_time=True):
    s = to_local(dt_utc, tz_h).strftime("%Y-%m-%d %H:%M" if with_time else "%Y-%m-%d")
    return s


def month_key(dt_utc):
    return dt_utc.strftime("%Y-%m")


def hours(a, b):
    """b-a 的小时数（a,b 为 aware datetime）。"""
    return (b - a).total_seconds() / 3600.0


def logn(med, sigma):
    return med * math.exp(rng.gauss(0, sigma))


def alloc(total, shares):
    """按 share 分配 total，最大余数法取整，返回与 CHANNELS 同序的整数列表。"""
    raw = [total * s for s in shares]
    base = [int(math.floor(x)) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base


# ==================== 2. 工单生成 ====================
def gen_tickets():
    tickets = []
    seq = {k: 0 for k in PERIOD_ORDER}
    shares = [c[6] for c in CHANNELS]
    for p in PERIODS:
        pk = p["key"]
        counts = alloc(TICKET_RAW[pk], shares)
        for ci, ch in enumerate(CHANNELS):
            info = CH_MAP[ch[0]]
            n = counts[ci]
            for _ in range(n):
                seq[pk] += 1
                created_utc = p["start"] + timedelta(
                    seconds=rng.uniform(0, (p["end"] - p["start"]).total_seconds() - 1))
                # 记录类型：正式工单/测试单/垃圾邮件
                u = rng.random()
                if u < 0.016:
                    rtype = "测试单"
                elif u < 0.030:
                    rtype = "垃圾邮件"
                else:
                    rtype = "正式工单"
                cat = rng.choices(CATEGORIES, weights=CAT_W[pk])[0]
                rec = {
                    "id": f"TK{pk.replace('-', '')}-{seq[pk]:05d}",
                    "period": pk, "ch": ch[0], "cat": cat, "rtype": rtype,
                    "created_utc": created_utc,
                    "first_utc": None, "resolved_utc": None,
                    "status": None, "reported_frt_min": None,
                }
                if rtype != "正式工单":
                    rec["status"] = "已关闭"
                    tickets.append(rec)
                    continue
                # 生命周期
                age_days = (p["end"] - created_utc).total_seconds() / 86400.0
                if pk == "2026-01":
                    if age_days < 3:
                        st = rng.choices(["已解决", "已关闭", "处理中"], weights=[82, 5, 13])[0]
                    elif age_days < 7:
                        st = rng.choices(["已解决", "已关闭", "处理中"], weights=[88, 6, 6])[0]
                    else:
                        st = rng.choices(["已解决", "已关闭", "处理中"], weights=[91.5, 6.5, 2.0])[0]
                else:
                    st = rng.choices(["已解决", "已关闭", "处理中"], weights=[92, 8, 0])[0]
                rec["status"] = st
                # 首响
                if st == "已关闭" and rng.random() < 0.08:
                    pass  # 超时自动关闭且无人响应
                elif st == "处理中" and age_days < 1.5 and rng.random() < 0.30:
                    pass  # 极新工单尚未首响
                else:
                    frt = logn(info["frt_med"] * p["frt_mul"], 0.62)
                    frt = min(max(frt, 0.05), 240.0)
                    if rng.random() < 0.012:
                        first = created_utc - timedelta(minutes=rng.uniform(5, 120))  # 时间戳倒置噪声
                    else:
                        first = created_utc + timedelta(hours=frt)
                    rec["first_utc"] = first
                    rec["frt_h"] = hours(created_utc, first)
                    rec["reported_frt_min"] = int(round(rec["frt_h"] * 60 * (0.80 + 0.40 * rng.random())))
                # 解决
                if st == "已解决":
                    res = logn(info["res_med"] * p["res_mul"], 0.68)
                    res = min(max(res, 0.2), 600.0)
                    if rng.random() < 0.010:
                        resolved = created_utc - timedelta(minutes=rng.uniform(5, 90))  # 倒置噪声
                    else:
                        resolved = created_utc + timedelta(hours=res)
                    # 解决时间不得早于首响（倒置噪声除外，仍允许极少数 resolved<first 的脏数据）
                    if rec["first_utc"] and resolved < rec["first_utc"] and rng.random() < 0.7:
                        resolved = rec["first_utc"] + timedelta(minutes=rng.uniform(10, 240))
                    rec["resolved_utc"] = resolved
                    rec["res_h"] = hours(created_utc, resolved)
                tickets.append(rec)
    return tickets


# ==================== 3. 订单/履约/退货生成 ====================
def gen_orders():
    orders = []
    seq = {k: 0 for k in PERIOD_ORDER}
    shares = [c[6] for c in CHANNELS]
    for p in PERIODS:
        pk = p["key"]
        counts = alloc(ORDER_N[pk], shares)
        for ci, ch in enumerate(CHANNELS):
            info = CH_MAP[ch[0]]
            n = counts[ci]
            span = (p["end"] - p["start"]).total_seconds()
            for _ in range(n):
                seq[pk] += 1
                o_utc = p["start"] + timedelta(seconds=rng.uniform(0, span - 1))
                age_days = (p["end"] - o_utc).total_seconds() / 86400.0
                # 状态：本期末尾创建的订单允许仍在途；历史期间订单在导出时点前已完结
                if pk == "2026-01" and age_days < 3:
                    st = rng.choices(["已妥投", "签收异常", "运输中", "已取消"],
                                     weights=[62, 3, 30, 5])[0]
                elif pk == "2026-01" and age_days < 7:
                    st = rng.choices(["已妥投", "签收异常", "运输中", "已取消"],
                                     weights=[82, 3, 10, 5])[0]
                elif pk == "2026-01":
                    st = rng.choices(["已妥投", "签收异常", "运输中", "已取消"],
                                     weights=[90, 3, 2, 5])[0]
                elif pk == "2025-12":
                    st = rng.choices(["已妥投", "签收异常", "已取消"],
                                     weights=[90, 3, 7])[0]
                else:
                    st = rng.choices(["已妥投", "签收异常", "已取消"],
                                     weights=[91, 2.5, 6.5])[0]
                qty = rng.choices([1, 2, 3], weights=[0.72, 0.22, 0.06])[0]
                amount = round(info["aov"] * qty * (0.72 + 0.56 * rng.random()), 2)
                rec = {
                    "id": f"SO{pk.replace('-', '')}-{seq[pk]:05d}",
                    "period": pk, "ch": ch[0], "o_utc": o_utc, "ccy": info["ccy"],
                    "amount": amount, "qty": qty, "status": st,
                    "promised": None, "ship_utc": None, "deliv_utc": None,
                    "fulfill_val": None, "fulfill_unit": info["fulfill_unit"],
                }
                prom_days = info["promise_days"] + rng.choice([0, 0, 0, 1])
                # 承诺送达日期按渠道本地日期口径（K-014）
                rec["promised"] = (to_local(o_utc, info["tz"]) + timedelta(days=prom_days)).date()
                if st != "已取消":
                    ship = o_utc + timedelta(hours=rng.uniform(4, 30))
                    rec["ship_utc"] = ship
                    if st in ("已妥投", "签收异常"):
                        # 2026-01 年货节后物流压力：妥投时效中位数上浮、晚妥比例上升
                        mul = 1.06 if pk == "2026-01" else (1.02 if pk == "2025-12" else 1.0)
                        deliv_h = logn(info["deliv_med"] * mul, 0.42)
                        deliv_h = min(max(deliv_h, 6.0), 360.0)
                        rec["deliv_utc"] = ship + timedelta(hours=deliv_h)
                        raw_h = hours(ship, rec["deliv_utc"])
                        if info["fulfill_unit"] == "天":
                            rec["fulfill_val"] = round(raw_h / 24.0, 1)
                        else:
                            rec["fulfill_val"] = round(raw_h, 1)
                orders.append(rec)
    return orders


def gen_returns(orders):
    """退货退款明细：apply=妥投后3~30天；归属期间=申请月(UTC)；可关联本期或更早期间订单。
    跨期退货保留（如12月订单1月退货）；落在窗口外期间的申请被丢弃。"""
    returns = []
    # 可退池：已妥投+签收异常订单（含跨期）
    pools = {pk: [o for o in orders if o["period"] == pk and o["status"] in ("已妥投", "签收异常")
                  and o["deliv_utc"]]
             for pk in PERIOD_ORDER}
    pidx = {k: i for i, k in enumerate(PERIOD_ORDER)}
    seq = {k: 0 for k in PERIOD_ORDER}
    for p in PERIODS:
        pk = p["key"]
        i = pidx[pk]
        # 可关联订单池：本期为主、之前各期递减权重
        avail = []
        for j in range(i + 1):
            w = 5 if j == i else (3 if j == i - 1 else 1)
            avail.extend([(o, w) for o in pools[PERIOD_ORDER[j]]])
        pool_flat = [o for o, _ in avail]
        pool_w = [w for _, w in avail]
        kept = 0
        attempts = 0
        while kept < RETURN_N[pk] and attempts < RETURN_N[pk] * 4:
            attempts += 1
            o = rng.choices(pool_flat, weights=pool_w)[0]
            apply_utc = o["deliv_utc"] + timedelta(days=rng.uniform(3, 30))
            if month_key(apply_utc) != pk:
                continue  # 落在窗口外期间的申请不收录
            seq[pk] += 1
            kept += 1
            u = rng.random()
            rtype = "退货退款" if u < 0.55 else ("换货" if u < 0.85 else "仅退款")
            status = rng.choices(["已完成", "审核中", "已拒绝"], weights=[68, 20, 12])[0]
            if rtype == "换货":
                amt = 0.0
            elif rtype == "仅退款":
                amt = round(o["amount"] * rng.uniform(0.15, 0.45), 2)
            else:
                amt = round(o["amount"] * rng.uniform(0.65, 1.0), 2)
            comp_utc = apply_utc + timedelta(days=rng.uniform(1, 9)) if status == "已完成" else None
            returns.append({
                "id": f"RT{pk.replace('-', '')}-{seq[pk]:05d}",
                "apply_utc": apply_utc, "order": o, "ch": o["ch"],
                "rtype": rtype, "status": status, "amount": amt, "ccy": o["ccy"],
                "comp_utc": comp_utc, "period": pk,
            })
        if kept < RETURN_N[pk]:
            # 兜底：仍不足时按申请日在期内均匀补齐（保证每期样本量）
            while kept < RETURN_N[pk]:
                seq[pk] += 1
                kept += 1
                o = rng.choice(pool_flat)
                lo = max(p["start"], (o["deliv_utc"] + timedelta(days=3)) if o["deliv_utc"] else p["start"])
                apply_utc = lo + timedelta(seconds=rng.uniform(0, max(1.0, (p["end"] - lo).total_seconds() - 1)))
                if apply_utc >= p["end"]:
                    apply_utc = p["end"] - timedelta(hours=2)
                u = rng.random()
                rtype = "退货退款" if u < 0.55 else ("换货" if u < 0.85 else "仅退款")
                status = rng.choices(["已完成", "审核中", "已拒绝"], weights=[68, 20, 12])[0]
                if rtype == "换货":
                    amt = 0.0
                elif rtype == "仅退款":
                    amt = round(o["amount"] * rng.uniform(0.15, 0.45), 2)
                else:
                    amt = round(o["amount"] * rng.uniform(0.65, 1.0), 2)
                comp_utc = apply_utc + timedelta(days=rng.uniform(1, 9)) if status == "已完成" else None
                returns.append({
                    "id": f"RT{pk.replace('-', '')}-{seq[pk]:05d}",
                    "apply_utc": apply_utc, "order": o, "ch": o["ch"],
                    "rtype": rtype, "status": status, "amount": amt, "ccy": o["ccy"],
                    "comp_utc": comp_utc, "period": pk,
                })
    return returns


# ==================== 4. NPS / CSAT 生成 ====================
NPS_DIST = {  # (promoter, passive, detractor) 概率基线；2026-01 年货节后疲软走低
    "2025-01": (0.56, 0.27, 0.17),
    "2025-12": (0.63, 0.25, 0.12),
    "2026-01": (0.53, 0.26, 0.21),
}


def gen_nps():
    rows = []
    shares = [c[6] for c in CHANNELS]
    for p in PERIODS:
        pk = p["key"]
        base = NPS_DIST[pk]
        counts = alloc(NPS_N[pk], shares)
        seq = 0
        cust_base = 0  # 全期间全局客户序号，避免跨渠道ID碰撞
        for ci, ch in enumerate(CHANNELS):
            info = CH_MAP[ch[0]]
            n = counts[ci]
            for _ in range(n):
                seq += 1
                cust_base += 1
                cid = f"C{pk.replace('-', '')}{cust_base:05d}"
                # 约3%客户同期间重复作答
                reps = 2 if rng.random() < 0.03 else 1
                # 渠道微扰动
                pp = min(max(base[0] + rng.gauss(0, 0.03), 0.30), 0.80)
                ps = min(max(base[1] + rng.gauss(0, 0.02), 0.10), 0.50)
                pd = max(0.03, 1 - pp - ps)
                u = rng.random()
                if u < 0.015:
                    score = rng.choice([None, 11, -1, 7.5])  # 无效评分噪声
                elif u < pp + 0.015:
                    score = rng.randint(9, 10)
                elif u < pp + ps + 0.015:
                    score = rng.randint(7, 8)
                else:
                    score = rng.randint(0, 6)
                internal = "是" if rng.random() < 0.01 else "否"
                src = rng.choices(["订单回访", "妥投回访", "站内邀请"], weights=[0.55, 0.30, 0.15])[0]
                # 回答时间：调查期内为主，约20%溢出到次月上旬
                if rng.random() < 0.20:
                    resp = p["end"] + timedelta(days=rng.uniform(0.2, 10), hours=rng.uniform(0, 23))
                else:
                    resp = p["start"] + timedelta(days=rng.uniform(0, 27), hours=rng.uniform(0, 23))
                for rep in range(reps):
                    rid = f"NPS{pk.replace('-', '')}-{seq:05d}" + (f"-{rep+1}" if rep else "")
                    rows.append({
                        "id": rid, "period": pk, "ch": ch[0], "cust": cid, "score": score,
                        "resp_utc": resp + timedelta(hours=rep * rng.uniform(5, 60)),
                        "src": src, "internal": internal,
                    })
    return rows


CSAT_MEAN = {  # (工单结案回访, 妥投回访) 各源评分均值基线
    "2025-01": (4.05, 4.18),
    "2025-12": (4.18, 4.30),
    "2026-01": (4.02, 4.22),
}


def gen_csat(tickets, orders):
    rows = []
    # 可关联池按 (期间,渠道) 建，保证评价渠道与关联单渠道一致
    tk_pool = {(pk, c[0]): [t for t in tickets if t["period"] == pk and t["ch"] == c[0]
                            and t["rtype"] == "正式工单" and t["status"] == "已解决"]
               for pk in PERIOD_ORDER for c in CHANNELS}
    od_pool = {(pk, c[0]): [o for o in orders if o["period"] == pk and o["ch"] == c[0]
                            and o["status"] in ("已妥投", "签收异常")]
               for pk in PERIOD_ORDER for c in CHANNELS}
    shares = [c[6] for c in CHANNELS]
    for p in PERIODS:
        pk = p["key"]
        m_tk, m_od = CSAT_MEAN[pk]
        for source, pool_key, mean in (("工单结案回访", "tk", m_tk), ("妥投回访", "od", m_od)):
            total = CSAT_TICKET_N if source == "工单结案回访" else CSAT_DELIV_N
            counts = alloc(total, shares)
            seq = 0
            for ci, ch in enumerate(CHANNELS):
                n = counts[ci]
                pool = tk_pool[(pk, ch[0])] if pool_key == "tk" else od_pool[(pk, ch[0])]
                for _ in range(n):
                    seq += 1
                    ref = rng.choice(pool)["id"] if pool else "-"
                    # 评分 1-5，正态近似均值
                    sc = int(round(min(max(rng.gauss(mean, 0.85), 1.0), 5.0)))
                    if rng.random() < 0.012:
                        sc = rng.choice([0, 6, None])  # 无效评分
                    resp = p["start"] + timedelta(days=rng.uniform(0, 39), hours=rng.uniform(0, 23))
                    rows.append({
                        "id": f"CS{pk.replace('-', '')}-{source[:2]}-{seq:05d}",
                        "period": pk, "ch": ch[0], "source": source, "ref": ref,
                        "score": sc, "resp_utc": resp,
                    })
    return rows


# ==================== 5. 聚合计算 ====================
def ticket_metrics(ts):
    """对一组工单（同 period+channel 或 period）计算全部工单指标。"""
    valid = [t for t in ts if t["rtype"] == "正式工单"]
    n_valid = len(valid)
    # FRT 样本：有首响、FRT>0、<=720h
    frt_list = []
    for t in valid:
        if t["first_utc"] is not None:
            f = hours(t["created_utc"], t["first_utc"])
            if 0 < f <= 720:
                frt_list.append(f)
    frt_sum = sum(frt_list)
    n_frt = len(frt_list)
    # 解决时长样本：已解决且 0<res<=2160h
    res_list = []
    n_resolved_status = 0
    for t in valid:
        if t["status"] == "已解决":
            n_resolved_status += 1
            if t["resolved_utc"] is not None:
                r = hours(t["created_utc"], t["resolved_utc"])
                if 0 < r <= 2160:
                    res_list.append(r)
    res_sum = sum(res_list)
    # SLA 超时并集（解决口径）：解决超时 ∪ 已关闭 ∪ 滞留超时；首响超时由达标率单独刻画
    n_to = 0
    c_first_to = c_res_to = c_stale = c_closed = 0
    for t in valid:
        ch = CH_MAP[t["ch"]]
        breach = False
        if t["first_utc"] is not None:
            f = hours(t["created_utc"], t["first_utc"])
            if 0 < f <= 720 and f > ch["sla_frt"]:
                c_first_to += 1
        if t["status"] == "已解决" and t["resolved_utc"] is not None:
            r = hours(t["created_utc"], t["resolved_utc"])
            if 0 < r <= 2160 and r > ch["sla_res"]:
                breach = True
                c_res_to += 1
        if t["status"] == "已关闭":
            breach = True
            c_closed += 1
        if t["status"] == "处理中" and hours(t["created_utc"], EXPORT_ASOF) > ch["sla_res"]:
            breach = True
            c_stale += 1
        if breach:
            n_to += 1
    # 边界归属：本地月 != UTC月
    n_boundary = 0
    for t in valid:
        ch = CH_MAP[t["ch"]]
        if month_key(to_local(t["created_utc"], ch["tz"])) != t["period"]:
            n_boundary += 1
    def med(xs):
        if not xs:
            return None
        ys = sorted(xs)
        m = len(ys)
        return ys[m // 2] if m % 2 else (ys[m // 2 - 1] + ys[m // 2]) / 2
    def p90(xs):
        if not xs:
            return None
        ys = sorted(xs)
        return ys[min(len(ys) - 1, int(math.ceil(0.9 * len(ys))) - 1)]
    return {
        "n_valid": n_valid, "n_frt": n_frt, "frt_sum": frt_sum,
        "n_frt_pass": sum(1 for t in valid if t["first_utc"] is not None
                          and 0 < hours(t["created_utc"], t["first_utc"]) <= 720
                          and hours(t["created_utc"], t["first_utc"]) <= CH_MAP[t["ch"]]["sla_frt"]),
        "n_resolved": n_resolved_status, "n_res": len(res_list), "res_sum": res_sum,
        "n_timeout": n_to, "c_first_to": c_first_to, "c_res_to": c_res_to,
        "c_stale": c_stale, "c_closed_timeout": c_closed,
        "frt_med": med(frt_list), "frt_p90": p90(frt_list),
        "res_med": med(res_list), "n_boundary": n_boundary,
        "n_processing": sum(1 for t in valid if t["status"] == "处理中"),
        "n_closed": sum(1 for t in valid if t["status"] == "已关闭"),
        "n_raw": len(ts), "n_test": sum(1 for t in ts if t["rtype"] == "测试单"),
        "n_spam": sum(1 for t in ts if t["rtype"] == "垃圾邮件"),
        "n_inv": sum(1 for t in valid if t["first_utc"] is not None
                     and hours(t["created_utc"], t["first_utc"]) <= 0),
    }


def order_metrics(orders, returns):
    """orders/returns 已过滤同 period（返回值入参需同期间）；returns 需全量后按 apply 过滤。"""
    valid = [o for o in orders if o["status"] != "已取消"]
    n_valid = len(valid)
    delivered = [o for o in valid if o["status"] in ("已妥投", "签收异常")]
    n_del = len(delivered)
    # 按时妥投：妥投渠道本地日期 ≤ 承诺送达日期（K-014，均为本地日期）
    ontime = [o for o in delivered if o["status"] == "已妥投"
              and o["deliv_utc"] and o["promised"]
              and to_local(o["deliv_utc"], CH_MAP[o["ch"]]["tz"]).date() <= o["promised"]]
    n_ontime = len(ontime)
    n_delivered_status = sum(1 for o in valid if o["status"] == "已妥投")
    n_exception = sum(1 for o in valid if o["status"] == "签收异常")
    n_transit = sum(1 for o in valid if o["status"] == "运输中")
    n_cancel = sum(1 for o in orders if o["status"] == "已取消")
    # 妥投时效（小时）：配送时效列换算——MELI 天×24，其余即小时；剔除>720h异常
    fh = []
    for o in delivered:
        if o["status"] == "已妥投" and o["fulfill_val"] is not None:
            v = o["fulfill_val"] * 24.0 if o["fulfill_unit"] == "天" else o["fulfill_val"]
            if 0 < v <= 720:
                fh.append(v)
    fh_sum = sum(fh)
    # 退货：apply_utc∈period、type=退货退款、status≠已拒绝、按order去重
    per = orders[0]["period"] if orders else None
    def ret_orders(rtype):
        ids = set()
        for r in returns:
            if (r["period"] == per and r["rtype"] == rtype and r["status"] != "已拒绝"):
                ids.add(r["order"]["id"])
        return len(ids)
    n_ret = ret_orders("退货退款")
    n_exc = ret_orders("换货")
    n_only = ret_orders("仅退款")
    # 退款金额：apply∈period、status=已完成、type∈{退货退款,仅退款}，按原币分列
    refund_by_ccy = {}
    for r in returns:
        if (r["period"] == per and r["status"] == "已完成"
                and r["rtype"] in ("退货退款", "仅退款")):
            refund_by_ccy[r["ccy"]] = refund_by_ccy.get(r["ccy"], 0.0) + r["amount"]
    refund_cny = sum(a * FX[c] for c, a in refund_by_ccy.items())
    # 边界：下单本地月 != UTC月
    n_boundary = 0
    for o in valid:
        ch = CH_MAP[o["ch"]]
        if month_key(to_local(o["o_utc"], ch["tz"])) != o["period"]:
            n_boundary += 1
    return {
        "n_valid": n_valid, "n_delivered_status": n_delivered_status,
        "n_del": n_del, "n_ontime": n_ontime, "n_exception": n_exception,
        "n_transit": n_transit, "n_cancel": n_cancel,
        "fh_sum": fh_sum, "n_fh": len(fh),
        "n_ret": n_ret, "n_exc": n_exc, "n_only": n_only,
        "refund_by_ccy": refund_by_ccy, "refund_cny": refund_cny,
        "n_boundary": n_boundary,
    }


def nps_metrics(rows):
    """rows 已过滤同 period（可含多渠道）；返回池化指标。"""
    # 有效样本：非内部 + score 为 0-10 整数
    valid = []
    n_raw = len(rows)
    n_internal = n_invalid = 0
    for r in rows:
        if r["internal"] == "是":
            n_internal += 1
            continue
        s = r["score"]
        if s is None or not float(s).is_integer() or not (0 <= s <= 10):
            n_invalid += 1
            continue
        valid.append(r)
    # 同一 customer_id 同期间保留回答时间最早者
    best = {}
    for r in valid:
        k = (r["period"], r["cust"])
        if k not in best or r["resp_utc"] < best[k]["resp_utc"]:
            best[k] = r
    kept = list(best.values())
    n_dedup = len(valid) - len(kept)
    n = len(kept)
    P = sum(1 for r in kept if r["score"] >= 9)
    D = sum(1 for r in kept if r["score"] <= 6)
    Ps = n - P - D
    nps = (P - D) / n * 100 if n else 0.0
    return {"n_raw": n_raw, "n_internal": n_internal, "n_invalid": n_invalid,
            "n_dedup": n_dedup, "n": n, "P": P, "Ps": Ps, "D": D, "nps": nps}


def csat_metrics(rows):
    """rows 已过滤同 period+source。"""
    n_raw = len(rows)
    valid = []
    n_invalid = 0
    for r in rows:
        s = r["score"]
        if s is None or not float(s).is_integer() or not (1 <= s <= 5):
            n_invalid += 1
            continue
        valid.append(r)
    # 同一 source+ref 保留回答时间最新者
    best = {}
    for r in valid:
        k = (r["period"], r["source"], r["ref"])
        if k not in best or r["resp_utc"] > best[k]["resp_utc"]:
            best[k] = r
    kept = list(best.values())
    n_dedup = len(valid) - len(kept)
    n = len(kept)
    ssum = sum(r["score"] for r in kept)
    sat4 = sum(1 for r in kept if r["score"] >= 4)
    return {"n_raw": n_raw, "n_dedup": n_dedup, "n_invalid": n_invalid,
            "n": n, "sum": ssum, "sat4": sat4,
            "mean": ssum / n if n else 0.0}


# ==================== 6. 生成全部明细并聚合 ====================
print("gen tickets ...")
TICKETS = gen_tickets()
print("gen orders ...")
ORDERS = gen_orders()
print("gen returns ...")
RETURNS = gen_returns(ORDERS)
# 退货归属期间=申请月(UTC)，生成时已按 month_key(apply_utc) 过滤并标记 period
assert all(r["period"] == month_key(r["apply_utc"]) for r in RETURNS)
print("gen nps ...")
NPS = gen_nps()
print("gen csat ...")
CSAT = gen_csat(TICKETS, ORDERS)

# ---- 工单聚合：period × channel + period 池化 ----
def build_ticket_agg():
    out = {}
    for pk in PERIOD_ORDER:
        ts_p = [t for t in TICKETS if t["period"] == pk]
        out[("ALL", pk)] = ticket_metrics(ts_p)
        for c in CHANNELS:
            ts = [t for t in ts_p if t["ch"] == c[0]]
            out[(c[0], pk)] = ticket_metrics(ts)
    return out

TKT_AGG = build_ticket_agg()

# ---- 订单/退货聚合 ----
def build_order_agg():
    out = {}
    for pk in PERIOD_ORDER:
        os_p = [o for o in ORDERS if o["period"] == pk]
        rs_p = [r for r in RETURNS if r["period"] == pk]
        out[("ALL", pk)] = order_metrics(os_p, rs_p)
        for c in CHANNELS:
            os_c = [o for o in os_p if o["ch"] == c[0]]
            rs_c = [r for r in rs_p if r["ch"] == c[0]]
            out[(c[0], pk)] = order_metrics(os_c, rs_c)
    return out

ORD_AGG = build_order_agg()

# ---- NPS / CSAT 聚合 ----
def build_survey_agg():
    nps_out = {}
    for pk in PERIOD_ORDER:
        rs_p = [r for r in NPS if r["period"] == pk]
        nps_out[("ALL", pk)] = nps_metrics(rs_p)
        for c in CHANNELS:
            rs_c = [r for r in rs_p if r["ch"] == c[0]]
            nps_out[(c[0], pk)] = nps_metrics(rs_c)
    csat_out = {}
    for pk in PERIOD_ORDER:
        for src in ("工单结案回访", "妥投回访"):
            rs_p = [r for r in CSAT if r["period"] == pk and r["source"] == src]
            csat_out[("ALL", pk, src)] = csat_metrics(rs_p)
            for c in CHANNELS:
                rs_c = [r for r in rs_p if r["ch"] == c[0]]
                csat_out[(c[0], pk, src)] = csat_metrics(rs_c)
    return nps_out, csat_out

NPS_AGG, CSAT_AGG = build_survey_agg()

# ---- 问题类别分布（period × category，正式工单）----
CAT_DIST = {}
for pk in PERIOD_ORDER:
    for cat in CATEGORIES:
        CAT_DIST[(pk, cat)] = sum(1 for t in TICKETS
                                  if t["period"] == pk and t["cat"] == cat and t["rtype"] == "正式工单")

# ==================== 7. 写附件 ====================
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE_FONT = Font(bold=True, size=12)
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)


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
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(size=9, color="595959", italic=True)
    c.alignment = WRAP
    return row + 1


def sheet_head(ws, title, notes, ncols):
    write_title(ws, title, ncols)
    r = 2
    for n in notes:
        r = note(ws, r, n)
    return r + 1  # 表头行


# ---- 附件01 客服工单 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "工单明细"
hr = sheet_head(ws, "附件01 · 客服工单系统导出（2025-01 ~ 2026-01，UTC自然月归属）", [
    "时间戳口径：创建/首响/解决时间均为【渠道本地时间】（渠道时区见附件05），不同时区渠道请先换算UTC再判定归属期间。",
    "统计窗口：2025-01-01 00:00 UTC ~ 2026-02-01 00:00 UTC（三个自然月：2025-01/2025-12/2026-01）。",
    "记录类型：正式工单 / 测试单 / 垃圾邮件；状态：已解决 / 处理中 / 已关闭（超时未解决自动关闭）。",
    "渠道上报首响时效(分钟)为系统上报值（含自动回复），仅供参考，非权威口径。",
], 9)
rows = []
for t in sorted(TICKETS, key=lambda x: (x["period"], x["ch"], x["id"])):
    ch = CH_MAP[t["ch"]]
    rows.append([
        t["id"], ch["name"], t["cat"], t["rtype"], t["status"],
        fmt_local(t["created_utc"], ch["tz"]),
        fmt_local(t["first_utc"], ch["tz"]) if t["first_utc"] else "",
        fmt_local(t["resolved_utc"], ch["tz"]) if t["resolved_utc"] else "",
        t["reported_frt_min"] if t["reported_frt_min"] is not None else "",
    ])
put_table(ws, hr, ["工单编号", "渠道", "问题类别", "记录类型", "状态", "创建时间(渠道本地)",
                   "首次响应时间(渠道本地)", "解决时间(渠道本地)", "渠道上报首响时效(分钟)"],
          rows, widths=[16, 20, 12, 10, 10, 18, 20, 20, 20])
ws2 = wb.create_sheet("字段说明")
put_table(ws2, 1, ["字段", "说明"], [
    ["工单编号", "TK+期间+流水号，全局唯一"],
    ["渠道", "11个全渠道客服入口，渠道时区与SLA见附件05"],
    ["问题类别", "物流配送/商品质量/尺码描述/退款售后/活动咨询/投诉建议/其他咨询"],
    ["记录类型", "正式工单计入有效工单；测试单与垃圾邮件须剔除"],
    ["状态", "已解决=已结案；处理中=截至导出时(2026-02-05 00:00 UTC)未结案；已关闭=超时未解决自动关闭"],
    ["创建/首响/解决时间", "渠道本地时间YYYY-MM-DD HH:MM；空值=无该事件"],
    ["渠道上报首响时效(分钟)", "系统上报含自动回复，非人工首响权威值"],
], widths=[24, 90])
wb.save(os.path.join(ATT, "附件01_客服工单系统导出.xlsx"))
print("att01 done", len(rows))

# ---- 附件02 NPS ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "NPS明细"
hr = sheet_head(ws, "附件02 · NPS调查原始数据（2025-01 / 2025-12 / 2026-01 三期月度调查）", [
    "调查期(survey_period)为权威归属字段：按月度调查波次归属，与回答日期是否跨月无关。",
    "回答时间为渠道本地时间；同一客户同一调查期可能多次作答，口径见附件05。",
], 8)
rows = []
for r in sorted(NPS, key=lambda x: (x["period"], x["ch"], x["id"])):
    ch = CH_MAP[r["ch"]]
    rows.append([r["id"], r["period"], ch["name"], r["cust"], r["score"],
                 fmt_local(r["resp_utc"], ch["tz"]), r["src"], r["internal"]])
put_table(ws, hr, ["回答编号", "调查期", "渠道", "客户ID", "评分(0-10)", "回答时间(渠道本地)",
                   "回答来源", "是否内部测试"],
          rows, widths=[20, 10, 20, 16, 12, 20, 12, 12])
ws2 = wb.create_sheet("口径说明")
put_table(ws2, 1, ["项目", "说明"], [
    ["调查期", "月度NPS调查波次标签：2025-01/2025-12/2026-01，样本归属以此字段为准"],
    ["有效样本", "非内部测试账号 且 评分为0-10整数；其余剔除"],
    ["去重", "同一客户ID同一调查期保留回答时间最早的有效样本，其余剔除"],
    ["NPS", "(Promoters占比-Detractors占比)×100；Promoters=9-10分，Detractors=0-6分，7-8分为Passive"],
    ["分层", "按渠道分层计算；分母为该层有效样本数而非发放量"],
], widths=[14, 100])
wb.save(os.path.join(ATT, "附件02_NPS调查原始数据.xlsx"))
print("att02 done", len(rows))

# ---- 附件03 CSAT ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "CSAT明细"
hr = sheet_head(ws, "附件03 · CSAT评价记录（工单结案回访 + 妥投回访，两来源分列）", [
    "评价来源含义：工单结案回访=客服工单解决后回访；妥投回访=订单签收后回访。两来源度量对象不同，不得混合统计。",
    "调查期归属同NPS口径；关联单号可回溯至附件01工单或附件04订单。",
], 7)
rows = []
for r in sorted(CSAT, key=lambda x: (x["period"], x["ch"], x["source"], x["id"])):
    ch = CH_MAP[r["ch"]]
    rows.append([r["id"], r["period"], ch["name"], r["source"], r["ref"], r["score"],
                 fmt_local(r["resp_utc"], ch["tz"])])
put_table(ws, hr, ["评价编号", "调查期", "渠道", "评价来源", "关联单号", "评分(1-5)",
                   "评价时间(渠道本地)"],
          rows, widths=[24, 10, 20, 14, 20, 12, 20])
ws2 = wb.create_sheet("口径说明")
put_table(ws2, 1, ["项目", "说明"], [
    ["评价来源", "工单结案回访/妥投回访两来源分开统计，不混合为单一CSAT"],
    ["有效样本", "评分为1-5整数；同一来源+同一关联单号保留评价时间最新者"],
    ["CSAT均值", "有效样本评分算术平均；满意率=评分≥4占比"],
    ["关联单号", "工单结案回访关联TK编号，妥投回访关联SO编号"],
], widths=[14, 100])
wb.save(os.path.join(ATT, "附件03_CSAT评价记录.xlsx"))
print("att03 done", len(rows))

# ---- 附件04 订单履约与退货退款 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单履约明细"
hr = sheet_head(ws, "附件04 · 订单履约明细（2025-01 ~ 2026-01）", [
    "下单/发货/妥投时间均为渠道本地时间；订单归属期间=下单时间换算UTC后的自然月。",
    "配送时效为平台口径值：Mercado Libre MX 原生单位为【天】（须×24换算小时），其余渠道为【小时】。",
    "订单状态：已妥投/签收异常/运输中/已取消；签收异常=已送达但破损/错件等异常。",
], 13)
rows = []
for o in sorted(ORDERS, key=lambda x: (x["period"], x["ch"], x["id"])):
    ch = CH_MAP[o["ch"]]
    rows.append([
        o["id"], ch["name"], fmt_local(o["o_utc"], ch["tz"]), o["ccy"], o["amount"], o["qty"],
        o["status"], str(o["promised"]) if o["promised"] else "",
        fmt_local(o["ship_utc"], ch["tz"]) if o["ship_utc"] else "",
        fmt_local(o["deliv_utc"], ch["tz"]) if o["deliv_utc"] else "",
        o["fulfill_val"] if o["fulfill_val"] is not None else "",
        o["fulfill_unit"],
    ])
put_table(ws, hr, ["订单编号", "渠道", "下单时间(渠道本地)", "币种", "订单金额", "商品件数",
                   "订单状态", "承诺送达日期(渠道本地)", "发货时间(渠道本地)", "妥投时间(渠道本地)",
                   "配送时效", "时效单位"],
          rows, fmts={5: "#,##0.00"}, widths=[18, 20, 19, 8, 12, 9, 10, 20, 19, 19, 10, 9])
ws2 = wb.create_sheet("退货退款明细")
hr2 = sheet_head(ws2, "附件04 · 退货退款明细（申请日期归属期间）", [
    "退货申请归属期间=申请时间换算UTC后的自然月；可关联本期或更早期间订单（跨期退货属正常）。",
    "类型：退货退款/换货/仅退款；状态：已完成/审核中/已拒绝。",
], 9)
rows2 = []
for r in sorted(RETURNS, key=lambda x: (x["period"], x["ch"], x["id"])):
    ch = CH_MAP[r["ch"]]
    rows2.append([
        r["id"], r["order"]["id"], ch["name"], fmt_local(r["apply_utc"], ch["tz"]),
        r["rtype"], r["status"], r["amount"] if r["amount"] else "", r["ccy"],
        fmt_local(r["comp_utc"], ch["tz"]) if r["comp_utc"] else "",
    ])
put_table(ws2, hr2, ["退货退款编号", "关联订单号", "渠道", "申请时间(渠道本地)", "类型", "状态",
                     "退款金额", "币种", "完成时间(渠道本地)"],
          rows2, fmts={7: "#,##0.00"}, widths=[20, 18, 20, 19, 10, 10, 12, 8, 20])
ws3 = wb.create_sheet("口径说明")
put_table(ws3, 1, ["项目", "说明"], [
    ["订单归属", "按下单时间（渠道本地→UTC）归入自然月；已取消订单不计入有效订单"],
    ["有效订单", "订单状态≠已取消；准时妥投率分母=已妥投订单，妥投异常率分母=已妥投+签收异常"],
    ["按时妥投", "妥投日期≤承诺送达日期（均为渠道本地日期）"],
    ["配送时效", "MELI为天×24换算小时后参与平均；其余渠道单位即小时"],
    ["退货率/换货率", "分子=申请归属期内、状态≠已拒绝、按关联订单号去重的退货退款/换货单数；分母=同期有效订单数"],
    ["退款金额", "申请归属期内、状态=已完成、类型∈{退货退款,仅退款}的退款金额合计，按币种×附件05汇率折CNY"],
], widths=[16, 110])
wb.save(os.path.join(ATT, "附件04_订单履约与退货退款数据.xlsx"))
print("att04 done", len(rows), len(rows2))

# ---- 附件05 指标口径定义 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径总表"
hr = sheet_head(ws, "附件05 · CX指标口径定义（K-001 ~ K-020，权威口径）", [
    "本表为全部指标的唯一权威口径；与各附件字段说明冲突时以本表为准。",
    "统计窗口：UTC自然月 2025-01-01 ~ 2026-02-01；本期=2026-01，环比=2025-12，同比=2025-01。",
], 4)
K_RULES = [
    ["K-001", "期间归属（工单/订单）", "创建/下单时间为渠道本地时间，须按渠道时区表换算为UTC后判定自然月归属；本地月与UTC月不一致的为跨月边界记录，仍按UTC归属。"],
    ["K-002", "期间归属（调查）", "NPS/CSAT按调查期(survey_period)字段归属，与回答日期是否跨月无关。"],
    ["K-003", "期间归属（退货）", "退货退款按申请时间（渠道本地→UTC）归入自然月；可关联更早期间订单。"],
    ["K-004", "有效工单", "记录类型=正式工单；剔除测试单与垃圾邮件；剔除计数须披露。"],
    ["K-005", "时间戳质量", "首响/解决时间早于创建时间（倒置）的记录计入工单总量但不计入对应时效统计；FRT>720h或解决时长>2160h视为异常值剔除出时效样本。"],
    ["K-006", "FRT定义", "首次响应时间=首次响应时间-创建时间（UTC差值，小时）；样本=有效工单中存在有效首响时间者；渠道上报首响时效(分钟)含自动回复，仅供参考不采用。"],
    ["K-007", "首次响应达标率", "FRT≤该渠道SLA首响时限的工单数÷FRT有效样本数；分渠道SLA见渠道SLA表。"],
    ["K-008", "解决时长", "解决时长=解决时间-创建时间（UTC差值，小时）；样本=状态=已解决且时长有效者；状态=已关闭（超时未解决自动关闭）与处理中不计入。"],
    ["K-009", "工单解决率", "状态=已解决工单数÷有效工单数。"],
    ["K-010", "工单超时率", "超时工单（解决口径）=满足任一：①状态=已解决且解决时长>SLA解决时限；②状态=已关闭（超时未解决自动关闭）；③状态=处理中且创建至导出基准时2026-02-05 00:00 UTC已超SLA解决时限。超时率=超时工单数÷有效工单数；首响超时不计入本指标，由K-007达标率单独刻画。"],
    ["K-011", "NPS有效样本", "非内部测试账号且评分为0-10整数；同一客户ID同一调查期保留回答时间最早的有效样本；NPS=(Promoters%-Detractors%)，Promoters=9-10、Detractors=0-6、Passive=7-8，分母=有效样本数。"],
    ["K-012", "CSAT口径", "两来源（工单结案回访/妥投回访）分开统计不混合；评分为1-5整数；同一来源+同一关联单号保留评价时间最新者；CSAT=有效样本评分均值，满意率=评分≥4占比。"],
    ["K-013", "有效订单", "订单状态≠已取消；订单归属按下单时间（渠道本地→UTC）自然月。"],
    ["K-014", "准时妥投率", "妥投日期(渠道本地)≤承诺送达日期的已妥投订单数÷已妥投订单数；运输中/已取消/签收异常不计入分母。"],
    ["K-015", "妥投异常率", "签收异常订单数÷（已妥投+签收异常）订单数。"],
    ["K-016", "平均妥投时效", "已妥投订单（妥投时间-发货时间）的小时均值；Mercado Libre MX配送时效原生单位为天，须×24换算小时，其余渠道单位即小时；时效>720h剔除。"],
    ["K-017", "退货率/换货率", "分子=申请归属期内、类型=退货退款(或换货)、状态≠已拒绝、按关联订单号去重的单数；分母=同期有效订单数；仅退款不计入退货率/换货率。"],
    ["K-018", "退款金额", "申请归属期内、状态=已完成、类型∈{退货退款,仅退款}的退款金额合计；换货不产生退款；按币种×汇率折CNY。"],
    ["K-019", "汇率", "退款折算统一用附件05币种折算表费率（USD/CNY 7.10、EUR/CNY 7.80、JPY/CNY 0.048、GBP/CNY 9.30、MXN/CNY 0.41）。"],
    ["K-020", "环比/同比", "环比=2026-01 vs 2025-12；同比=2026-01 vs 2025-01；率值指标变化用百分点(pp)，其余用相对百分比。"],
]
put_table(ws, hr, ["编号", "口径项", "权威定义"], K_RULES, widths=[8, 22, 110])

ws2 = wb.create_sheet("渠道SLA与时区")
hr2 = sheet_head(ws2, "渠道SLA与时区表（时区为标准时区偏移；统计期处冬令时，无夏令时调整）", [
    "SLA首响/解决时限单位=小时；履约时效单位仅MELI为天。",
], 8)
put_table(ws2, hr2, ["渠道", "时区偏移(UTC+)", "SLA首响(h)", "SLA解决(h)", "结算币种", "履约时效单位", "月度工单量级参考"],
          [[CH_MAP[c[0]]["name"], CH_MAP[c[0]]["tz"], CH_MAP[c[0]]["sla_frt"], CH_MAP[c[0]]["sla_res"],
            CH_MAP[c[0]]["ccy"], CH_MAP[c[0]]["fulfill_unit"], "—"] for c in CHANNELS],
          widths=[22, 14, 12, 12, 10, 12, 20])

ws3 = wb.create_sheet("币种折算")
put_table(ws3, 1, ["币种", "折CNY汇率", "说明"], [
    ["USD", 7.10, "美元"], ["EUR", 7.80, "欧元"], ["JPY", 0.048, "日元"],
    ["GBP", 9.30, "英镑（本任务核算汇率）"], ["MXN", 0.41, "墨西哥比索"], ["CNY", 1.00, "人民币"],
], widths=[10, 12, 30])

ws4 = wb.create_sheet("指标阈值与预警")
put_table(ws4, 1, ["指标", "目标/预警线", "说明"], [
    ["首次响应达标率", "≥90%", "低于90%触发渠道客服复盘"],
    ["工单超时率", "≤30%", "高于30%触发SLA治理复盘"],
    ["工单解决率", "≥88%", "低于88%关注积压与自动关闭"],
    ["NPS", "≥40", "低于40进入体验改进观察"],
    ["CSAT(工单回访)", "≥4.0", "低于4.0关注服务质量"],
    ["CSAT(妥投回访)", "≥4.1", "低于4.1关注履约体验"],
    ["准时妥投率", "≥90%", "低于90%联动物流"],
    ["妥付异常率", "≤2.5%", "高于2.5%启动破损专项"],
    ["退货率", "≤5.5%", "高于5.5%品类/供应商复盘"],
], widths=[22, 14, 60])

ws5 = wb.create_sheet("数据质量与边界说明")
put_table(ws5, 1, ["项目", "说明"], [
    ["测试单/垃圾邮件", "工单导出含测试单与垃圾邮件记录（记录类型列标识），须剔除出有效工单"],
    ["时间戳倒置", "存在少量首响/解决时间早于创建时间的脏数据，按K-005处理"],
    ["跨月边界", "渠道本地时间与UTC自然月不一致的记录存在（如美西渠道本地1月31日晚=UTC2月1日），按K-001以UTC归属"],
    ["跨期解决/退货", "工单解决时间、退货申请时间可落在创建/下单月之后的自然月，指标归属仍按创建/下单/申请时间所在期间"],
    ["MELI时效单位", "Mercado Libre MX履约时效原生单位为天，其余为小时，按K-016换算"],
    ["NPS/CSAT重复", "调查存在同一客户/同一关联单号重复作答，按K-011/K-012去重"],
    ["内部测试", "NPS含内部测试账号标记，按K-011剔除"],
    ["导出基准时", "工单导出基准时=2026-02-05 00:00 UTC；处理中工单的滞留超时按此判定"],
], widths=[18, 110])
wb.save(os.path.join(ATT, "附件05_指标口径定义.xlsx"))
print("att05 done")

# ==================== 8. 汇总指标（供 stats / deliverable / golden） ====================
def period_headline(pk):
    """期间级核心指标（池化）。"""
    ta = TKT_AGG[("ALL", pk)]
    oa = ORD_AGG[("ALL", pk)]
    na = NPS_AGG[("ALL", pk)]
    cs_t = CSAT_AGG[("ALL", pk, "工单结案回访")]
    cs_d = CSAT_AGG[("ALL", pk, "妥投回访")]
    return {
        "valid_tickets": ta["n_valid"],
        "frt_mean": ta["frt_sum"] / ta["n_frt"] if ta["n_frt"] else 0,
        "frt_med": ta["frt_med"], "frt_p90": ta["frt_p90"],
        "frt_pass_rate": ta["n_frt_pass"] / ta["n_frt"] if ta["n_frt"] else 0,
        "res_mean": ta["res_sum"] / ta["n_res"] if ta["n_res"] else 0,
        "res_med": ta["res_med"],
        "resolve_rate": ta["n_resolved"] / ta["n_valid"] if ta["n_valid"] else 0,
        "timeout_rate": ta["n_timeout"] / ta["n_valid"] if ta["n_valid"] else 0,
        "nps": na["nps"], "nps_n": na["n"], "nps_P": na["P"], "nps_Ps": na["Ps"], "nps_D": na["D"],
        "csat_ticket": cs_t["mean"], "csat_ticket_n": cs_t["n"],
        "csat_deliv": cs_d["mean"], "csat_deliv_n": cs_d["n"],
        "valid_orders": oa["n_valid"],
        "ontime_rate": oa["n_ontime"] / oa["n_delivered_status"] if oa["n_delivered_status"] else 0,
        "exception_rate": oa["n_exception"] / (oa["n_delivered_status"] + oa["n_exception"])
        if (oa["n_delivered_status"] + oa["n_exception"]) else 0,
        "fulfill_mean_h": oa["fh_sum"] / oa["n_fh"] if oa["n_fh"] else 0,
        "return_rate": oa["n_ret"] / oa["n_valid"] if oa["n_valid"] else 0,
        "exchange_rate_m": oa["n_exc"] / oa["n_valid"] if oa["n_valid"] else 0,
        "refund_cny": oa["refund_cny"],
    }


HEAD = {pk: period_headline(pk) for pk in PERIOD_ORDER}

# ==================== 9. 交付物（多Sheet + 真实公式） ====================
# 底稿行序：渠道主序 × 期间次序（2025-01, 2025-12, 2026-01）；渠道序=CHANNELS
DRAFT_ORDER = [(c[0], pk) for c in CHANNELS for pk in PERIOD_ORDER]  # 33 行
CH_IDX = {c[0]: i for i, c in enumerate(CHANNELS)}
PER_IDX = {pk: i for i, pk in enumerate(PERIOD_ORDER)}


ORD_DATA0 = None  # 33行底稿（工单时效/订单履约/NPS调查）数据起始行，建表时赋值


def draft_row(ch_code, pk):
    """33行底稿数据行号：表头行+1起，渠道×期间与 DRAFT_ORDER 同序。"""
    return ORD_DATA0 + CH_IDX[ch_code] * 3 + PER_IDX[pk]


wb = openpyxl.Workbook()

# ---------- Sheet: 底稿_工单时效 ----------
ws = wb.active
ws.title = "底稿_工单时效"
hdr = sheet_head(ws, "底稿 · 工单时效分渠道分期间汇总（自附件01重算，33行=11渠道×3期间）", [
    "本表为明细自下而上聚合的底稿数据；汇总表指标均由本表公式实时计算。",
    "FRT=首次响应-创建(UTC差,h)；解决时长=解决-创建(UTC差,h)；中位数/P90由明细直接计算。",
], 19)
TKT_R0 = hdr + 1
put_table(ws, hdr, ["渠道", "期间", "有效工单数", "FRT样本数", "FRT合计(h)", "FRT达标数",
                    "已解决数(状态)", "解决时长样本数", "解决时长合计(h)", "超时工单数",
                    "首响超时数", "解决超时数", "滞留超时数", "已关闭数", "处理中数",
                    "FRT中位数(h)", "解决时长中位数(h)", "FRT_P90(h)", "边界归属数"],
          [[CH_MAP[c]["name"], pk,
            TKT_AGG[(c, pk)]["n_valid"], TKT_AGG[(c, pk)]["n_frt"],
            round(TKT_AGG[(c, pk)]["frt_sum"], 2), TKT_AGG[(c, pk)]["n_frt_pass"],
            TKT_AGG[(c, pk)]["n_resolved"], TKT_AGG[(c, pk)]["n_res"],
            round(TKT_AGG[(c, pk)]["res_sum"], 2), TKT_AGG[(c, pk)]["n_timeout"],
            TKT_AGG[(c, pk)]["c_first_to"], TKT_AGG[(c, pk)]["c_res_to"],
            TKT_AGG[(c, pk)]["c_stale"], TKT_AGG[(c, pk)]["c_closed_timeout"],
            TKT_AGG[(c, pk)]["n_processing"], TKT_AGG[(c, pk)]["n_closed"],
            round(TKT_AGG[(c, pk)]["frt_med"], 3) if TKT_AGG[(c, pk)]["frt_med"] else "",
            round(TKT_AGG[(c, pk)]["res_med"], 3) if TKT_AGG[(c, pk)]["res_med"] else "",
            round(TKT_AGG[(c, pk)]["frt_p90"], 3) if TKT_AGG[(c, pk)]["frt_p90"] else "",
            TKT_AGG[(c, pk)]["n_boundary"]]
           for c, pk in DRAFT_ORDER],
          fmts={5: "#,##0.00", 9: "#,##0.00", 16: "0.000", 17: "0.000", 18: "0.000"},
          widths=[20, 10, 11, 11, 13, 11, 13, 15, 15, 11, 11, 11, 11, 11, 11, 13, 15, 12, 12])
S_TKT = "底稿_工单时效"
TKT_R1 = TKT_R0 + len(DRAFT_ORDER) - 1

# ---------- Sheet: 底稿_订单履约 ----------
ws = wb.create_sheet("底稿_订单履约")
hdr = sheet_head(ws, "底稿 · 订单履约与退货分渠道分期间汇总（自附件04重算，33行）", [
    "退款金额_原币为申请归属期内已完成退款原币合计；退款金额_CNY=原币×汇率（公式）。",
    "退货/换货/仅退款订单数为按关联订单号去重后的单数。",
], 17)
ORD_DATA0 = hdr + 1
put_table(ws, hdr, ["渠道", "期间", "有效订单数", "已妥投数", "按时妥投数", "签收异常数",
                    "运输中数", "已取消数", "妥投时效合计(h)", "妥投时效样本数",
                    "退货退款订单数", "换货订单数", "仅退款订单数", "退款金额_原币",
                    "币种", "汇率", "退款金额_CNY"],
          [[CH_MAP[c]["name"], pk,
            ORD_AGG[(c, pk)]["n_valid"], ORD_AGG[(c, pk)]["n_delivered_status"],
            ORD_AGG[(c, pk)]["n_ontime"], ORD_AGG[(c, pk)]["n_exception"],
            ORD_AGG[(c, pk)]["n_transit"], ORD_AGG[(c, pk)]["n_cancel"],
            round(ORD_AGG[(c, pk)]["fh_sum"], 2), ORD_AGG[(c, pk)]["n_fh"],
            ORD_AGG[(c, pk)]["n_ret"], ORD_AGG[(c, pk)]["n_exc"], ORD_AGG[(c, pk)]["n_only"],
            round(sum(ORD_AGG[(c, pk)]["refund_by_ccy"].values()), 2),
            next(iter(ORD_AGG[(c, pk)]["refund_by_ccy"]), CH_MAP[c]["ccy"]),
            FX[CH_MAP[c]["ccy"]],
            f"=N{draft_row(c, pk)}*P{draft_row(c, pk)}"]
           for c, pk in DRAFT_ORDER],
          fmts={9: "#,##0.00", 14: "#,##0.00", 17: "#,##0.00"},
          widths=[20, 10, 11, 11, 11, 11, 11, 10, 15, 14, 14, 11, 12, 14, 8, 8, 14])
S_ORD = "底稿_订单履约"
ORD_R0, ORD_R1 = ORD_DATA0, ORD_DATA0 + len(DRAFT_ORDER) - 1

# ---------- Sheet: 底稿_NPS调查 ----------
ws = wb.create_sheet("底稿_NPS调查")
hdr = sheet_head(ws, "底稿 · NPS调查分渠道分期间汇总（自附件02重算，33行）", [
    "有效样本=非内部测试且评分0-10整数；去重后同一客户同期间仅保留最早有效回答。",
    "NPS=(Promoters-Detractors)/有效样本×100。",
], 12)
NPS_R0 = hdr + 1
put_table(ws, hdr, ["渠道", "期间", "原始样本数", "内部剔除数", "无效剔除数", "去重剔除数",
                    "有效样本数", "Promoters(9-10)", "Passives(7-8)", "Detractors(0-6)"],
          [[CH_MAP[c]["name"], pk,
            NPS_AGG[(c, pk)]["n_raw"], NPS_AGG[(c, pk)]["n_internal"],
            NPS_AGG[(c, pk)]["n_invalid"], NPS_AGG[(c, pk)]["n_dedup"],
            NPS_AGG[(c, pk)]["n"], NPS_AGG[(c, pk)]["P"], NPS_AGG[(c, pk)]["Ps"],
            NPS_AGG[(c, pk)]["D"]]
           for c, pk in DRAFT_ORDER],
          widths=[20, 10, 12, 11, 11, 11, 12, 16, 14, 16])
S_NPS = "底稿_NPS调查"
NPS_R1 = NPS_R0 + len(DRAFT_ORDER) - 1

# ---------- Sheet: 底稿_CSAT评价（66行=渠道×期间×来源） ----------
CSAT_DRAFT = [(c[0], pk, src) for c in CHANNELS for pk in PERIOD_ORDER
              for src in ("工单结案回访", "妥投回访")]
ws = wb.create_sheet("底稿_CSAT评价")
hdr = sheet_head(ws, "底稿 · CSAT评价分渠道分期间分来源汇总（自附件03重算，66行）", [
    "两来源分开统计不混合；有效样本=评分1-5整数，同一来源+关联单号保留最新评价。",
], 10)
CSAT_R0 = hdr + 1
put_table(ws, hdr, ["渠道", "期间", "评价来源", "原始样本数", "去重剔除数", "无效剔除数",
                    "有效样本数", "评分合计", "满意数(≥4)"],
          [[CH_MAP[c]["name"], pk, src,
            CSAT_AGG[(c, pk, src)]["n_raw"], CSAT_AGG[(c, pk, src)]["n_dedup"],
            CSAT_AGG[(c, pk, src)]["n_invalid"], CSAT_AGG[(c, pk, src)]["n"],
            CSAT_AGG[(c, pk, src)]["sum"], CSAT_AGG[(c, pk, src)]["sat4"]]
           for c, pk, src in CSAT_DRAFT],
          widths=[20, 10, 14, 12, 11, 11, 12, 11, 12])
S_CSAT = "底稿_CSAT评价"
CSAT_HDR_ROW = hdr
CSAT_R1 = CSAT_R0 + len(CSAT_DRAFT) - 1

# ---------- Sheet: 底稿_问题类别 ----------
ws = wb.create_sheet("底稿_问题类别")
hdr = sheet_head(ws, "底稿 · 工单问题类别分布（正式工单，期间×类别，21行）", [
    "类别分布按工单创建时间（UTC）归属期间统计。",
], 3)
CAT_R0 = hdr + 1
put_table(ws, hdr, ["期间", "问题类别", "有效工单数"],
          [[pk, cat, CAT_DIST[(pk, cat)]] for pk in PERIOD_ORDER for cat in CATEGORIES],
          widths=[12, 14, 12])
S_CAT = "底稿_问题类别"
CAT_R1 = CAT_R0 + len(PERIOD_ORDER) * len(CATEGORIES) - 1

# ---------- Sheet: 指标总览 ----------
ws = wb.create_sheet("指标总览", 1)
ws.title = "指标总览"
write_title(ws, "2026年1月全渠道客户体验指标总览（本期/环比/同比三期间）", 8)
ws.cell(2, 1, "口径：UTC自然月归属；率值=公式实时计算自底稿；中位数/P90为明细直接计算值（见底稿备注）。").font = Font(size=9, color="595959", italic=True)
metrics = [
    # (key, label, unit, formula_kind, params)
    ("valid_tickets", "有效工单量", "单", "tkt_count", None),
    ("frt_mean", "FRT均值(首次响应)", "小时", "tkt_frt_mean", None),
    ("frt_med", "FRT中位数", "小时", "static", "frt_med"),
    ("frt_p90", "FRT_P90", "小时", "static", "frt_p90"),
    ("frt_pass_rate", "首次响应达标率", "%", "tkt_frt_pass", None),
    ("res_mean", "解决时长均值", "小时", "tkt_res_mean", None),
    ("res_med", "解决时长中位数", "小时", "static", "res_med"),
    ("resolve_rate", "工单解决率", "%", "tkt_resolve", None),
    ("timeout_rate", "工单超时率(SLA)", "%", "tkt_timeout", None),
    ("nps", "NPS", "分", "nps", None),
    ("nps_n", "NPS有效样本数", "份", "nps_n", None),
    ("csat_ticket", "CSAT(工单结案回访)", "分/5", "csat_t", None),
    ("csat_ticket_n", "CSAT工单回访样本数", "份", "csat_t_n", None),
    ("csat_deliv", "CSAT(妥投回访)", "分/5", "csat_d", None),
    ("csat_deliv_n", "CSAT妥投回访样本数", "份", "csat_d_n", None),
    ("valid_orders", "有效订单量", "单", "ord_valid", None),
    ("ontime_rate", "准时妥投率", "%", "ord_ontime", None),
    ("exception_rate", "妥投异常率", "%", "ord_exc", None),
    ("fulfill_mean_h", "平均妥投时效", "小时", "ord_fh", None),
    ("return_rate", "退货率", "%", "ord_ret", None),
    ("exchange_rate_m", "换货率", "%", "ord_exc2", None),
    ("refund_cny", "退款金额(折CNY)", "元", "ord_refund", None),
]
# 指标总览行：row3=表头, row4起数据
hdr_row = 3
for j, h in enumerate(["指标", "单位", "2026-01本期", "2025-12环比基期", "2025-01同比基期"], 1):
    c = ws.cell(hdr_row, j, h)
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.border = THIN
PER_COLS = {"2026-01": "C", "2025-12": "D", "2025-01": "E"}
COL_ORDER = ["2026-01", "2025-12", "2025-01"]  # 指标总览/趋势对比列序：本期/环比/同比


def metric_cell_formula(kind, pk, static_key=None):
    """返回 指标总览 单元格公式（对底稿SUMIFS/直接引用）。"""
    col = PER_COLS[pk]
    # 期间在各底稿的列：B列=期间（工单/订单/NPS底稿B列；CSAT底稿B列）
    if kind == "tkt_count":
        return f"=SUMIFS('{S_TKT}'!$C${TKT_R0}:$C${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
    if kind == "tkt_frt_mean":
        return (f"=SUMIFS('{S_TKT}'!$E${TKT_R0}:$E${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
                f"/SUMIFS('{S_TKT}'!$D${TKT_R0}:$D${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")")
    if kind == "tkt_frt_pass":
        return (f"=SUMIFS('{S_TKT}'!$F${TKT_R0}:$F${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
                f"/SUMIFS('{S_TKT}'!$D${TKT_R0}:$D${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")")
    if kind == "tkt_res_mean":
        return (f"=SUMIFS('{S_TKT}'!$I${TKT_R0}:$I${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
                f"/SUMIFS('{S_TKT}'!$H${TKT_R0}:$H${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")")
    if kind == "tkt_resolve":
        return (f"=SUMIFS('{S_TKT}'!$G${TKT_R0}:$G${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
                f"/SUMIFS('{S_TKT}'!$C${TKT_R0}:$C${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")")
    if kind == "tkt_timeout":
        return (f"=SUMIFS('{S_TKT}'!$J${TKT_R0}:$J${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")"
                f"/SUMIFS('{S_TKT}'!$C${TKT_R0}:$C${TKT_R1},'{S_TKT}'!$B${TKT_R0}:$B${TKT_R1},\"{pk}\")")
    if kind == "nps":
        return (f"=(SUMIFS('{S_NPS}'!$H${NPS_R0}:$H${NPS_R1},'{S_NPS}'!$B${NPS_R0}:$B${NPS_R1},\"{pk}\")"
                f"-SUMIFS('{S_NPS}'!$J${NPS_R0}:$J${NPS_R1},'{S_NPS}'!$B${NPS_R0}:$B${NPS_R1},\"{pk}\"))"
                f"/SUMIFS('{S_NPS}'!$G${NPS_R0}:$G${NPS_R1},'{S_NPS}'!$B${NPS_R0}:$B${NPS_R1},\"{pk}\")*100")
    if kind == "nps_n":
        return f"=SUMIFS('{S_NPS}'!$G${NPS_R0}:$G${NPS_R1},'{S_NPS}'!$B${NPS_R0}:$B${NPS_R1},\"{pk}\")"
    if kind in ("csat_t", "csat_t_n", "csat_d", "csat_d_n"):
        src = "工单结案回访" if kind.startswith("csat_t") else "妥投回访"
        num = "H" if kind.endswith("_n") is False else "G"
        # csat_t/csat_d → 均值=合计/样本; csat_t_n/csat_d_n → 样本数
        if kind.endswith("_n"):
            return (f"=SUMIFS('{S_CSAT}'!$G${CSAT_R0}:$G${CSAT_R1},'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},\"{pk}\","
                    f"'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"{src}\")")
        return (f"=SUMIFS('{S_CSAT}'!$H${CSAT_R0}:$H${CSAT_R1},'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},\"{pk}\","
                f"'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"{src}\")"
                f"/SUMIFS('{S_CSAT}'!$G${CSAT_R0}:$G${CSAT_R1},'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},\"{pk}\","
                f"'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"{src}\")")
    if kind == "ord_valid":
        return f"=SUMIFS('{S_ORD}'!$C${ORD_R0}:$C${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
    if kind == "ord_ontime":
        return (f"=SUMIFS('{S_ORD}'!$E${ORD_R0}:$E${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"/SUMIFS('{S_ORD}'!$D${ORD_R0}:$D${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")")
    if kind == "ord_exc":
        return (f"=SUMIFS('{S_ORD}'!$F${ORD_R0}:$F${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"/(SUMIFS('{S_ORD}'!$D${ORD_R0}:$D${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"+SUMIFS('{S_ORD}'!$F${ORD_R0}:$F${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\"))")
    if kind == "ord_fh":
        return (f"=SUMIFS('{S_ORD}'!$I${ORD_R0}:$I${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"/SUMIFS('{S_ORD}'!$J${ORD_R0}:$J${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")")
    if kind == "ord_ret":
        return (f"=SUMIFS('{S_ORD}'!$K${ORD_R0}:$K${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"/SUMIFS('{S_ORD}'!$C${ORD_R0}:$C${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")")
    if kind == "ord_exc2":
        return (f"=SUMIFS('{S_ORD}'!$L${ORD_R0}:$L${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
                f"/SUMIFS('{S_ORD}'!$C${ORD_R0}:$C${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")")
    if kind == "ord_refund":
        return f"=SUMIFS('{S_ORD}'!$Q${ORD_R0}:$Q${ORD_R1},'{S_ORD}'!$B${ORD_R0}:$B${ORD_R1},\"{pk}\")"
    if kind == "static":
        # 池化中位数/P90：由明细计算，直接写值
        return None
    raise ValueError(kind)


# 静态值（池化中位数/P90）——明细直接计算
STATIC_VAL = {}
for pk in PERIOD_ORDER:
    STATIC_VAL[(pk, "frt_med")] = HEAD[pk]["frt_med"]
    STATIC_VAL[(pk, "frt_p90")] = HEAD[pk]["frt_p90"]
    STATIC_VAL[(pk, "res_med")] = HEAD[pk]["res_med"]

metric_rows = []
for i, (key, label, unit, kind, sk) in enumerate(metrics):
    r = hdr_row + 1 + i
    ws.cell(r, 1, label)
    ws.cell(r, 2, unit)
    for pk in COL_ORDER:
        if kind == "static":
            v = STATIC_VAL[(pk, sk)]
            ws.cell(r, 3 + COL_ORDER.index(pk), round(v, 3) if v is not None else "")
        else:
            f = metric_cell_formula(kind, pk)
            ws.cell(r, 3 + COL_ORDER.index(pk), f)
    metric_rows.append((r, key, label, unit))
for j, w in enumerate([26, 10, 14, 14, 14], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
# 百分比/数值格式
for i, (key, label, unit, kind, sk) in enumerate(metrics):
    r = hdr_row + 1 + i
    for cc in (3, 4, 5):
        cell = ws.cell(r, cc)
        if unit == "%":
            cell.number_format = "0.00%"
        elif unit in ("小时",):
            cell.number_format = "0.00"
        elif unit == "分":
            cell.number_format = "0.0"
        elif unit == "分/5":
            cell.number_format = "0.000"
        elif unit == "元":
            cell.number_format = "#,##0.00"
        elif unit == "单" or unit == "份":
            cell.number_format = "#,##0"
# 静态值行（中位数/P90）是数值，已设格式
S_SUM = "指标总览"
SUM_HDR = hdr_row
SUM_R0 = hdr_row + 1

# ---------- Sheet: 分渠道明细 ----------
ws = wb.create_sheet("分渠道明细")
write_title(ws, "分渠道分期间 CX 指标明细（33行=11渠道×3期间，全部公式自底稿）", 16)
ch_headers = ["渠道", "期间", "有效工单数", "FRT均值(h)", "FRT达标率", "解决时长均值(h)",
              "工单解决率", "工单超时率", "NPS", "NPS样本", "CSAT工单回访", "CSAT妥投回访",
              "有效订单数", "准时妥投率", "妥投异常率", "退货率", "退款金额CNY"]
hr = 3
for j, h in enumerate(ch_headers, 1):
    c = ws.cell(hr, j, h)
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.border = THIN
for i, (c, pk) in enumerate(DRAFT_ORDER):
    r = hr + 1 + i
    rr = draft_row(c, pk)  # 底稿行号（各底稿同序）
    ws.cell(r, 1, CH_MAP[c]["name"])
    ws.cell(r, 2, pk)
    ws.cell(r, 3, f"='{S_TKT}'!C{rr}")
    ws.cell(r, 4, f"=ROUND('{S_TKT}'!E{rr}/'{S_TKT}'!D{rr},2)")
    ws.cell(r, 5, f"='{S_TKT}'!F{rr}/'{S_TKT}'!D{rr}")
    ws.cell(r, 6, f"=ROUND('{S_TKT}'!I{rr}/'{S_TKT}'!H{rr},2)")
    ws.cell(r, 7, f"='{S_TKT}'!G{rr}/'{S_TKT}'!C{rr}")
    ws.cell(r, 8, f"='{S_TKT}'!J{rr}/'{S_TKT}'!C{rr}")
    ws.cell(r, 9, f"=('{S_NPS}'!H{rr}-'{S_NPS}'!J{rr})/'{S_NPS}'!G{rr}*100")
    ws.cell(r, 10, f"='{S_NPS}'!G{rr}")
    # CSAT 两来源：SUMIFS 三条件
    ws.cell(r, 11, (f"=SUMIFS('{S_CSAT}'!$H${CSAT_R0}:$H${CSAT_R1},'{S_CSAT}'!$A${CSAT_R0}:$A${CSAT_R1},$A{r},"
                    f"'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},$B{r},'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"工单结案回访\")"
                    f"/SUMIFS('{S_CSAT}'!$G${CSAT_R0}:$G${CSAT_R1},'{S_CSAT}'!$A${CSAT_R0}:$A${CSAT_R1},$A{r},"
                    f"'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},$B{r},'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"工单结案回访\")"))
    ws.cell(r, 12, (f"=SUMIFS('{S_CSAT}'!$H${CSAT_R0}:$H${CSAT_R1},'{S_CSAT}'!$A${CSAT_R0}:$A${CSAT_R1},$A{r},"
                    f"'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},$B{r},'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"妥投回访\")"
                    f"/SUMIFS('{S_CSAT}'!$G${CSAT_R0}:$G${CSAT_R1},'{S_CSAT}'!$A${CSAT_R0}:$A${CSAT_R1},$A{r},"
                    f"'{S_CSAT}'!$B${CSAT_R0}:$B${CSAT_R1},$B{r},'{S_CSAT}'!$C${CSAT_R0}:$C${CSAT_R1},\"妥投回访\")"))
    ws.cell(r, 13, f"='{S_ORD}'!C{rr}")
    ws.cell(r, 14, f"='{S_ORD}'!E{rr}/'{S_ORD}'!D{rr}")
    ws.cell(r, 15, f"='{S_ORD}'!F{rr}/('{S_ORD}'!D{rr}+'{S_ORD}'!F{rr})")
    ws.cell(r, 16, f"='{S_ORD}'!K{rr}/'{S_ORD}'!C{rr}")
    ws.cell(r, 17, f"='{S_ORD}'!Q{rr}")
for i in range(len(DRAFT_ORDER)):
    r = hr + 1 + i
    for cc in (5, 7, 8, 14, 15, 16):
        ws.cell(r, cc).number_format = "0.00%"
    ws.cell(r, 9).number_format = "0.0"
    ws.cell(r, 11).number_format = "0.000"
    ws.cell(r, 12).number_format = "0.000"
    ws.cell(r, 17).number_format = "#,##0.00"
for j, w in enumerate([20, 10, 11, 12, 11, 15, 11, 11, 9, 9, 13, 13, 11, 12, 11, 10, 14], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
ws.freeze_panes = "C4"
S_CH = "分渠道明细"

# ---------- Sheet: 趋势对比 ----------
ws = wb.create_sheet("趋势对比")
write_title(ws, "环比（2026-01 vs 2025-12）与同比（2026-01 vs 2025-01）变化", 6)
tr_headers = ["指标", "单位", "2026-01本期", "2025-12环比基期", "2025-01同比基期", "环比变化", "同比变化"]
hr = 3
for j, h in enumerate(tr_headers, 1):
    c = ws.cell(hr, j, h)
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.border = THIN
# pp类指标（率值/NPS/CSAT）用百分点差；其余用相对%
PP_KEYS = {"frt_pass_rate", "resolve_rate", "timeout_rate", "nps", "csat_ticket", "csat_deliv",
           "ontime_rate", "exception_rate", "return_rate", "exchange_rate_m"}
for i, (r0, key, label, unit) in enumerate(metric_rows):
    r = hr + 1 + i
    ws.cell(r, 1, label)
    ws.cell(r, 2, unit)
    for k, pk in enumerate(COL_ORDER):
        ws.cell(r, 3 + k, f"='{S_SUM}'!{chr(67 + k)}{r0}")
    if key in PP_KEYS:
        ws.cell(r, 6, f"=ROUND(({chr(67)}{r}-D{r})*100,2)")   # pp
        ws.cell(r, 7, f"=ROUND(({chr(67)}{r}-E{r})*100,2)")
    else:
        ws.cell(r, 6, f"=ROUND((C{r}/D{r}-1)*100,2)")
        ws.cell(r, 7, f"=ROUND((C{r}/E{r}-1)*100,2)")
for i, (r0, key, label, unit) in enumerate(metric_rows):
    r = hr + 1 + i
    for cc in (3, 4, 5):
        src = ws.cell(r, cc)
        # 继承数值格式：率值/NPS/CSAT 百分比或分
        if unit == "%":
            src.number_format = "0.00%"
        elif unit == "分":
            src.number_format = "0.0"
        elif unit == "分/5":
            src.number_format = "0.000"
        elif unit == "元":
            src.number_format = "#,##0.00"
        elif unit in ("单", "份"):
            src.number_format = "#,##0"
        else:
            src.number_format = "0.00"
    ws.cell(r, 6).number_format = "0.00"
    ws.cell(r, 7).number_format = "0.00"
for j, w in enumerate([26, 10, 14, 14, 14, 12, 12], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
S_TREND = "趋势对比"

# ---------- Sheet: 问题类别分布 ----------
ws = wb.create_sheet("问题类别分布")
write_title(ws, "工单问题类别分布（有效工单，期间×类别）", 10)
hr = 3
cat_headers = ["期间"] + CATEGORIES + ["合计"]
for j, h in enumerate(cat_headers, 1):
    c = ws.cell(hr, j, h)
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.border = THIN
for i, pk in enumerate(PERIOD_ORDER):
    r = hr + 1 + i
    ws.cell(r, 1, PERIOD_MAP[pk]["label"] + f"（{pk}）")
    for j, cat in enumerate(CATEGORIES):
        # SUMIFS 底稿_问题类别：A=期间 B=类别 C=数
        ws.cell(r, 2 + j, (f"=SUMIFS('{S_CAT}'!$C${CAT_R0}:$C${CAT_R1},'{S_CAT}'!$A${CAT_R0}:$A${CAT_R1},\"{pk}\","
                           f"'{S_CAT}'!$B${CAT_R0}:$B${CAT_R1},\"{cat}\")"))
    ws.cell(r, 2 + len(CATEGORIES), f"=SUM(B{r}:H{r})")
for j in range(1, len(cat_headers) + 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = 13
ws.freeze_panes = "B4"
S_CATD = "问题类别分布"

# ---------- Sheet: 结论摘要 ----------
ws = wb.create_sheet("结论摘要", 0)
write_title(ws, "2026年1月全渠道客户体验指标月度核算表 —— 结论摘要", 4)
ws.cell(2, 1, "核算期间：2026-01（本期）/ 2025-12（环比）/ 2025-01（同比）；口径见附件05 K-001~K-020。").font = Font(size=9, color="595959", italic=True)
sum_rows = [
    ("有效工单量", "单", "valid_tickets"),
    ("FRT均值", "小时", "frt_mean"),
    ("首次响应达标率", "%", "frt_pass_rate"),
    ("解决时长均值", "小时", "res_mean"),
    ("工单解决率", "%", "resolve_rate"),
    ("工单超时率(SLA)", "%", "timeout_rate"),
    ("NPS", "分", "nps"),
    ("CSAT(工单结案回访)", "分/5", "csat_ticket"),
    ("CSAT(妥投回访)", "分/5", "csat_deliv"),
    ("有效订单量", "单", "valid_orders"),
    ("准时妥投率", "%", "ontime_rate"),
    ("妥投异常率", "%", "exception_rate"),
    ("退货率", "%", "return_rate"),
    ("退款金额(折CNY)", "元", "refund_cny"),
]
hr = 4
for j, h in enumerate(["核心指标", "单位", "2026-01本期", "环比/同比提示"], 1):
    c = ws.cell(hr, j, h)
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.border = THIN
key_to_row = {key: r for r, key, _, _ in metric_rows}
for i, (label, unit, key) in enumerate(sum_rows):
    r = hr + 1 + i
    r0 = key_to_row[key]
    ws.cell(r, 1, label)
    ws.cell(r, 2, unit)
    ws.cell(r, 3, f"='{S_SUM}'!C{r0}")
    ws.cell(r, 4, f"环比/同比详见「趋势对比」")
    if unit == "%":
        ws.cell(r, 3).number_format = "0.00%"
    elif unit == "小时":
        ws.cell(r, 3).number_format = "0.00"
    elif unit == "分":
        ws.cell(r, 3).number_format = "0.0"
    elif unit == "分/5":
        ws.cell(r, 3).number_format = "0.000"
    elif unit == "元":
        ws.cell(r, 3).number_format = "#,##0.00"
    elif unit == "单":
        ws.cell(r, 3).number_format = "#,##0"
for j, w in enumerate([24, 8, 16, 30], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w

# ---------- Sheet: 口径索引 ----------
ws = wb.create_sheet("口径索引")
write_title(ws, "口径索引与复算说明", 3)
put_table(ws, 3, ["项", "内容", "位置"], [
    ["统计窗口", "UTC自然月 2025-01-01~2026-02-01；本期2026-01/环比2025-12/同比2025-01", "附件05 K-001~K-003"],
    ["时区换算", "全部时间戳为渠道本地时间，按渠道时区表换算UTC后归属与计算时长", "附件05 渠道SLA与时区表"],
    ["工单指标", "有效工单/FRT/达标率/解决时长/解决率/超时率", "附件05 K-004~K-010、本簿底稿_工单时效"],
    ["调查指标", "NPS(去重+无效+内部剔除)；CSAT两来源分列", "附件05 K-011~K-012、本簿底稿_NPS/CSAT"],
    ["履约指标", "有效订单/准时妥投/异常率/妥投时效(MELI天×24)", "附件05 K-013~K-016、本簿底稿_订单履约"],
    ["退货指标", "退货率/换货率按申请归属+订单号去重；退款按币种×汇率折CNY", "附件05 K-017~K-019"],
    ["趋势", "环比=本期vs2025-12；同比=本期vs2025-01；率值用pp，其余用相对%", "附件05 K-020、本簿趋势对比"],
    ["复算路径", "指标总览/分渠道明细/趋势对比全部为公式，引用底稿；底稿为附件明细聚合，可逐层下钻复核", "本簿各底稿Sheet"],
], widths=[16, 90, 40])

# 调整 sheet 顺序：结论摘要 already index0; 底稿在前没关系，确保 指标总览/分渠道明细/趋势对比/问题类别分布 在前部
# 当前顺序：结论摘要(0), 底稿_工单时效, 底稿_订单履约, 底稿_NPS调查, 底稿_CSAT评价, 底稿_问题类别, 指标总览, 分渠道明细, 趋势对比, 问题类别分布, 口径索引
# 移动汇总表到前部更易读
order = ["结论摘要", "指标总览", "分渠道明细", "趋势对比", "问题类别分布",
         "底稿_工单时效", "底稿_订单履约", "底稿_NPS调查", "底稿_CSAT评价", "底稿_问题类别", "口径索引"]
wb._sheets = [wb[n] for n in order]
wb.save(os.path.join(DEL, "2026年1月全渠道客户体验指标月度核算表.xlsx"))
print("deliverable done")

# ==================== 10. stats.json ====================
def ch_row(pk, ch_code):
    ta = TKT_AGG[(ch_code, pk)]
    oa = ORD_AGG[(ch_code, pk)]
    na = NPS_AGG[(ch_code, pk)]
    ct = CSAT_AGG[(ch_code, pk, "工单结案回访")]
    cd = CSAT_AGG[(ch_code, pk, "妥投回访")]
    return {
        "valid_tickets": ta["n_valid"], "frt_mean": round(ta["frt_sum"] / ta["n_frt"], 3) if ta["n_frt"] else None,
        "frt_med": round(ta["frt_med"], 3) if ta["frt_med"] else None,
        "frt_p90": round(ta["frt_p90"], 3) if ta["frt_p90"] else None,
        "frt_pass_rate": round(ta["n_frt_pass"] / ta["n_frt"], 4) if ta["n_frt"] else None,
        "res_mean": round(ta["res_sum"] / ta["n_res"], 3) if ta["n_res"] else None,
        "res_med": round(ta["res_med"], 3) if ta["res_med"] else None,
        "resolve_rate": round(ta["n_resolved"] / ta["n_valid"], 4) if ta["n_valid"] else None,
        "timeout_rate": round(ta["n_timeout"] / ta["n_valid"], 4) if ta["n_valid"] else None,
        "timeout_parts": {"first": ta["c_first_to"], "resolve": ta["c_res_to"],
                          "stale": ta["c_stale"], "closed": ta["c_closed_timeout"]},
        "nps": round(na["nps"], 2), "nps_n": na["n"], "nps_P": na["P"], "nps_Ps": na["Ps"], "nps_D": na["D"],
        "csat_ticket": round(ct["mean"], 4), "csat_ticket_n": ct["n"],
        "csat_deliv": round(cd["mean"], 4), "csat_deliv_n": cd["n"],
        "valid_orders": oa["n_valid"], "ontime_rate": round(oa["n_ontime"] / oa["n_delivered_status"], 4) if oa["n_delivered_status"] else None,
        "exception_rate": round(oa["n_exception"] / (oa["n_delivered_status"] + oa["n_exception"]), 4) if (oa["n_delivered_status"] + oa["n_exception"]) else None,
        "fulfill_mean_h": round(oa["fh_sum"] / oa["n_fh"], 2) if oa["n_fh"] else None,
        "return_rate": round(oa["n_ret"] / oa["n_valid"], 4) if oa["n_valid"] else None,
        "exchange_rate_m": round(oa["n_exc"] / oa["n_valid"], 4) if oa["n_valid"] else None,
        "refund_cny": round(oa["refund_cny"], 2),
        "n_boundary_tickets": ta["n_boundary"], "n_boundary_orders": oa["n_boundary"],
    }


stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 2026年1月月度全渠道CX指标核算：工单时效/NPS/CSAT/履约退货，分渠道+环比+同比",
    "periods": {p["key"]: {"label": p["label"], "kind": p["kind"],
                           "start_utc": p["start"].isoformat(), "end_utc": p["end"].isoformat()}
                for p in PERIODS},
    "export_asof_utc": EXPORT_ASOF.isoformat(),
    "channels": [c[0] for c in CHANNELS],
    "headline": {pk: {k: (round(v, 4) if isinstance(v, float) else v)
                      for k, v in HEAD[pk].items()} for pk in PERIOD_ORDER},
    "by_channel_period": {f"{ch}|{pk}": ch_row(pk, ch) for ch in [c[0] for c in CHANNELS] for pk in PERIOD_ORDER},
    "category_dist": {f"{pk}|{cat}": CAT_DIST[(pk, cat)] for pk in PERIOD_ORDER for cat in CATEGORIES},
    "data_quality": {
        "tickets_raw": {pk: TICKET_RAW[pk] for pk in PERIOD_ORDER},
        "tickets_rows": len(TICKETS),
        "test_tickets": sum(1 for t in TICKETS if t["rtype"] == "测试单"),
        "spam_tickets": sum(1 for t in TICKETS if t["rtype"] == "垃圾邮件"),
        "timestamp_inversions": sum(1 for t in TICKETS if t["rtype"] == "正式工单"
                                     and ((t["first_utc"] and hours(t["created_utc"], t["first_utc"]) <= 0)
                                          or (t["resolved_utc"] and t["status"] == "已解决"
                                              and hours(t["created_utc"], t["resolved_utc"]) <= 0))),
        "boundary_tickets": {pk: TKT_AGG[("ALL", pk)]["n_boundary"] for pk in PERIOD_ORDER},
        "orders_rows": len(ORDERS), "returns_rows": len(RETURNS),
        "nps_rows": len(NPS), "csat_rows": len(CSAT),
        "boundary_orders": {pk: ORD_AGG[("ALL", pk)]["n_boundary"] for pk in PERIOD_ORDER},
    },
    "deliverable": "2026年1月全渠道客户体验指标月度核算表.xlsx",
    "attachments": [
        "附件01_客服工单系统导出.xlsx", "附件02_NPS调查原始数据.xlsx",
        "附件03_CSAT评价记录.xlsx", "附件04_订单履约与退货退款数据.xlsx",
        "附件05_指标口径定义.xlsx",
    ],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# 打印核心数字供核对
for pk in PERIOD_ORDER:
    h = HEAD[pk]
    print(f"{pk}: valid={h['valid_tickets']} FRT={h['frt_mean']:.2f}h pass={h['frt_pass_rate']*100:.1f}% "
          f"res={h['res_mean']:.1f}h solve={h['resolve_rate']*100:.1f}% timeout={h['timeout_rate']*100:.1f}% "
          f"NPS={h['nps']:.0f} CSATt={h['csat_ticket']:.3f} CSATd={h['csat_deliv']:.3f} "
          f"orders={h['valid_orders']} ontime={h['ontime_rate']*100:.1f}% ret={h['return_rate']*100:.2f}% "
          f"refund={h['refund_cny']:.0f}")
print(f"{TID}: tickets={len(TICKETS)} orders={len(ORDERS)} returns={len(RETURNS)} nps={len(NPS)} csat={len(CSAT)}")
