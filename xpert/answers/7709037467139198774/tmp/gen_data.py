#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467139198774 客户体验洞察工作流 > 计算客户体验指标（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 年货节专项周度监控——活动周 2026-01-28~02-03，
      前一周对照 2026-01-21~01-27，后一周对照 2026-02-04~02-10。
指标域：客服工单时效（FRT/首响达标率/解决时长/解决率）、NPS、CSAT（双来源）、
        履约（准时妥投率/妥投异常率）、退货（退货率/换货率/退款金额CNY）、
        预警阈值判定（跌破阈值触发专项归因）与活动周 vs 对照周差异分析。
与同 s3 姊妹题 T3（7709037458020896553，2026年1月月度核算）区隔：本题为周度专项监控口径。
与参考包 7705056353157861171（Q3季度核算）区隔：本题为年货节 3 周窗口 + 预警判定。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx + tmp/stats.json
所有指标均由原始明细行自下而上聚合计算，禁止硬编码。
"""
import json
import os
import random
import sys
from collections import defaultdict
from datetime import datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

TID = "7709037467139198774"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

RNG = random.Random(20260128)

# ============ 1. 业务窗口与渠道/SLA/汇率常量 ============
WEEKS = [
    {"key": "W-1", "label": "前对照周", "start": "2026-01-21", "end": "2026-01-27"},
    {"key": "W0", "label": "活动周", "start": "2026-01-28", "end": "2026-02-03"},
    {"key": "W+1", "label": "后对照周", "start": "2026-02-04", "end": "2026-02-10"},
]
WEEK_BY_KEY = {w["key"]: w for w in WEEKS}
WEEK_SPAN = {}
for w in WEEKS:
    s = datetime.strptime(w["start"], "%Y-%m-%d")
    e = datetime.strptime(w["end"], "%Y-%m-%d") + timedelta(days=1)
    WEEK_SPAN[w["key"]] = (s, e)

# 渠道：sla_h=首次响应SLA(小时)，ccy=结算币种，fx=CNY/单位外币
CHANNELS = {
    "Amazon US":        {"sla": 12.0, "ccy": "USD", "fx": 7.10},
    "Amazon EU":        {"sla": 12.0, "ccy": "EUR", "fx": 7.80},
    "Amazon JP":        {"sla": 12.0, "ccy": "JPY", "fx": 0.048},
    "Shopify 独立站":    {"sla": 24.0, "ccy": "USD", "fx": 7.10},
    "TikTok Shop US":   {"sla": 8.0,  "ccy": "USD", "fx": 7.10},
    "Mercado Libre MX": {"sla": 8.0,  "ccy": "MXN", "fx": 0.41, "mc_tz": True},
    "天猫官方旗舰店":      {"sla": 8.0,  "ccy": "CNY", "fx": 1.00},
    "O2O 即时零售":       {"sla": 8.0,  "ccy": "CNY", "fx": 1.00},
}
CH_LIST = list(CHANNELS.keys())

# 工单问题分类
CATS = ["物流时效咨询", "退换货退款", "发货延迟/缺货咨询", "商品质量/破损",
        "订单修改/取消", "账号与支付", "促销活动咨询", "其他咨询"]
CAT_W = {
    "W-1":  [0.18, 0.15, 0.10, 0.12, 0.10, 0.08, 0.07, 0.20],
    "W0":   [0.30, 0.23, 0.14, 0.11, 0.07, 0.05, 0.05, 0.05],
    "W+1":  [0.20, 0.17, 0.11, 0.12, 0.09, 0.07, 0.06, 0.18],
}
# 工单渠道权重（年货节活动周 TikTok US / Amazon US / 天猫占比上升）
TICKET_CH_W = {
    "W-1":  {"Amazon US": 0.20, "Amazon EU": 0.15, "Amazon JP": 0.08, "Shopify 独立站": 0.10,
             "TikTok Shop US": 0.13, "Mercado Libre MX": 0.10, "天猫官方旗舰店": 0.14, "O2O 即时零售": 0.10},
    "W0":   {"Amazon US": 0.24, "Amazon EU": 0.15, "Amazon JP": 0.08, "Shopify 独立站": 0.10,
             "TikTok Shop US": 0.17, "Mercado Libre MX": 0.09, "天猫官方旗舰店": 0.12, "O2O 即时零售": 0.05},
    "W+1":  {"Amazon US": 0.22, "Amazon EU": 0.15, "Amazon JP": 0.08, "Shopify 独立站": 0.10,
             "TikTok Shop US": 0.14, "Mercado Libre MX": 0.10, "天猫官方旗舰店": 0.13, "O2O 即时零售": 0.08},
}
# FRT 参数：(均值h, 标准差h) 按渠道×周
FRT_PARAM = {
    "W-1":  {"Amazon US": (5.2, 2.8), "Amazon EU": (5.6, 3.0), "Amazon JP": (5.0, 2.6),
             "Shopify 独立站": (7.5, 4.0), "TikTok Shop US": (4.6, 2.4),
             "Mercado Libre MX": (4.8, 2.5), "天猫官方旗舰店": (3.6, 1.9), "O2O 即时零售": (2.8, 1.5)},
    "W0":   {"Amazon US": (8.4, 4.6), "Amazon EU": (9.0, 4.9), "Amazon JP": (8.0, 4.3),
             "Shopify 独立站": (12.0, 6.5), "TikTok Shop US": (7.2, 3.8),
             "Mercado Libre MX": (7.6, 4.0), "天猫官方旗舰店": (5.6, 2.9), "O2O 即时零售": (4.2, 2.2)},
    "W+1":  {"Amazon US": (6.0, 3.3), "Amazon EU": (6.4, 3.5), "Amazon JP": (5.8, 3.1),
             "Shopify 独立站": (8.6, 4.6), "TikTok Shop US": (5.2, 2.7),
             "Mercado Libre MX": (5.5, 2.9), "天猫官方旗舰店": (4.0, 2.1), "O2O 即时零售": (3.1, 1.6)},
}
# 解决时长（首响后→解决）均值h —— W0 须显著拉长以跌破20h阈值
RES_MEAN_H = {"W-1": 11.5, "W0": 24.5, "W+1": 13.0}
# 状态分布 (已解决, 处理中, 已关闭) —— W0 积压致解决率跌破85%
STATUS_W = {"W-1": (0.885, 0.075, 0.040), "W0": (0.835, 0.090, 0.075), "W+1": (0.875, 0.080, 0.045)}
TICKET_VALID_TARGET = {"W-1": 560, "W0": 840, "W+1": 650}

# NPS 分值权重：(0-6 detractor, 7-8 passive, 9-10 promoter)
NPS_W = {
    "W-1":  (0.17, 0.26, 0.57),
    "W0":   (0.28, 0.27, 0.45),
    "W+1":  (0.21, 0.25, 0.54),
}
NPS_RAW_TARGET = {"W-1": 240, "W0": 265, "W+1": 250}
NPS_DUP_RATE = 0.12   # 周内同客户重复作答比例（去重后剔除）

# CSAT：分来源，score 1-5 权重 (1,2,3,4,5)
CSAT_W = {
    "W-1":  {"工单结案回访": [0.015, 0.030, 0.090, 0.310, 0.555],
             "妥投回访":   [0.012, 0.025, 0.080, 0.300, 0.583]},
    "W0":   {"工单结案回访": [0.050, 0.100, 0.220, 0.330, 0.300],
             "妥投回访":   [0.040, 0.090, 0.200, 0.340, 0.330]},
    "W+1":  {"工单结案回访": [0.025, 0.050, 0.130, 0.320, 0.475],
             "妥投回访":   [0.020, 0.040, 0.110, 0.330, 0.500]},
}
CSAT_RAW_TARGET = {"W-1": {"工单结案回访": 190, "妥投回访": 130},
                   "W0":  {"工单结案回访": 200, "妥投回访": 138},
                   "W+1": {"工单结案回访": 192, "妥投回访": 130}}
CSAT_DUP_RATE = 0.04  # 同关联单号重复评价（保留最新）

# 订单：周订单量目标
ORDER_TARGET = {"W-1": 2200, "W0": 3300, "W+1": 2600}
ORD_CH_W = {
    "W-1":  {"Amazon US": 0.18, "Amazon EU": 0.13, "Amazon JP": 0.07, "Shopify 独立站": 0.09,
             "TikTok Shop US": 0.11, "Mercado Libre MX": 0.11, "天猫官方旗舰店": 0.18, "O2O 即时零售": 0.13},
    "W0":   {"Amazon US": 0.21, "Amazon EU": 0.13, "Amazon JP": 0.07, "Shopify 独立站": 0.09,
             "TikTok Shop US": 0.14, "Mercado Libre MX": 0.10, "天猫官方旗舰店": 0.17, "O2O 即时零售": 0.09},
    "W+1":  {"Amazon US": 0.19, "Amazon EU": 0.13, "Amazon JP": 0.07, "Shopify 独立站": 0.09,
             "TikTok Shop US": 0.12, "Mercado Libre MX": 0.11, "天猫官方旗舰店": 0.18, "O2O 即时零售": 0.11},
}
ORDER_STATUS_W = {"W-1": (0.800, 0.150, 0.050), "W0": (0.755, 0.195, 0.050), "W+1": (0.815, 0.140, 0.045)}
# (已妥投, 运输中, 已取消)
# 准时妥投率（已妥投中 delivered<=promised）目标实现值：W-1≈.915 / W0≈.845 / W+1≈.895
ONTIME_BASE = {"W-1": 0.935, "W0": 0.865, "W+1": 0.915}
# 妥投异常率（已妥投中 exception=1）目标实现值：W-1≈.025 / W0≈.050 / W+1≈.026
EXC_BASE = {"W-1": 0.019, "W0": 0.048, "W+1": 0.020}
ORDER_CATS = ["大件出行", "喂养", "耗材", "家居", "洗护个护", "玩具"]
ORDER_CAT_W = [0.14, 0.20, 0.24, 0.14, 0.16, 0.12]
CAT_AMT = {"大件出行": (800, 2600), "喂养": (150, 450), "耗材": (60, 200),
           "家居": (200, 600), "洗护个护": (80, 260), "玩具": (90, 320)}
COUNTRIES = {"Amazon US": ["US"], "Amazon EU": ["DE", "UK"], "Amazon JP": ["JP"],
             "Shopify 独立站": ["US", "DE"], "TikTok Shop US": ["US"],
             "Mercado Libre MX": ["MX"], "天猫官方旗舰店": ["CN"], "O2O 即时零售": ["CN"]}
LEAD_DAYS = {"Amazon US": (5, 9), "Amazon EU": (6, 10), "Amazon JP": (4, 8),
             "Shopify 独立站": (4, 8), "TikTok Shop US": (3, 7),
             "Mercado Libre MX": (7, 14), "天猫官方旗舰店": (2, 5), "O2O 即时零售": (0, 1)}

# 退货退款：类型权重按周（W0 退货退款占比上升、换货受控）
RET_TYPES = ["退货退款", "换货", "仅退款"]
RET_TYPE_W = {"W-1":  [0.64, 0.20, 0.16],
              "W0":   [0.66, 0.16, 0.18],
              "W+1":  [0.64, 0.18, 0.18]}
RET_TYPE_W_OUT = [0.62, 0.22, 0.16]
RET_STATUS_W = {"已完成": 0.55, "处理中": 0.25, "运输中": 0.12, "已拒绝": 0.08}
RET_REASON_W = {
    "W-1":  {"质量问题": 0.20, "尺码不符": 0.15, "物流破损": 0.11, "不想要了": 0.19,
             "发错商品": 0.06, "效期问题": 0.03, "其他": 0.26},
    "W0":   {"质量问题": 0.24, "尺码不符": 0.12, "物流破损": 0.21, "不想要了": 0.14,
             "发错商品": 0.07, "效期问题": 0.03, "其他": 0.19},
    "W+1":  {"质量问题": 0.21, "尺码不符": 0.14, "物流破损": 0.13, "不想要了": 0.17,
             "发错商品": 0.06, "效期问题": 0.03, "其他": 0.26},
}
# 退货申请原始量目标（窗口内，含将被状态/去重过滤的记录）
RET_RAW_TARGET = {"W-1": 200, "W0": 370, "W+1": 230}
RET_OUT_TARGET = 95   # 窗口外申请噪声行
RET_DUP_RATE = 0.05   # 同订单同类型重复申请（去重测试）
RET_AMT = {"退货退款": (180, 1400), "仅退款": (20, 300), "换货": (0, 150)}

# 预警阈值（附件05 权威表）：(指标key, 名称, 单位, 阈值, 方向<=或>=)
ALERT_RULES = [
    ("frt_mean",      "客服工单FRT均值",        "小时", 6.0,  "<=", "W0"),
    ("sla_rate",      "首次响应达标率",          "%",   90.0, ">=", "W0"),
    ("res_mean",      "解决时长均值",            "小时", 20.0, "<=", "W0"),
    ("resolve_rate",  "工单解决率",              "%",   85.0, ">=", "W0"),
    ("nps",           "NPS",                    "分",   30.0, ">=", "W0"),
    ("csat_ticket",   "CSAT-工单结案回访",       "分/5", 4.00, ">=", "W0"),
    ("csat_deliver",  "CSAT-妥投回访",           "分/5", 4.00, ">=", "W0"),
    ("ontime_rate",   "准时妥投率",              "%",   88.0, ">=", "W0"),
    ("exc_rate",      "妥投异常率",              "%",   3.0,  "<=", "W0"),
    ("return_rate",   "退货率",                  "%",   5.5,  "<=", "W0"),
    ("exchange_rate", "换货率",                  "%",   2.0,  "<=", "W0"),
]

# ============ 2. 工具函数 ============
def weighted_choice(rng, items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def rand_dt_in_week(rng, wk_key):
    s, e = WEEK_SPAN[wk_key]
    span = (e - s).total_seconds()
    return s + timedelta(seconds=rng.uniform(0, span))


def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M")


def week_of_date(d):
    for w in WEEKS:
        if w["start"] <= d <= w["end"]:
            return w["key"]
    return None


def median(vals):
    if not vals:
        return None
    v = sorted(vals)
    n = len(v)
    if n % 2:
        return v[n // 2]
    return (v[n // 2 - 1] + v[n // 2]) / 2


def percentile(vals, p):
    if not vals:
        return None
    v = sorted(vals)
    k = (len(v) - 1) * p
    f = int(k)
    c = min(f + 1, len(v) - 1)
    return v[f] + (v[c] - v[f]) * (k - f)


def mean(vals):
    return sum(vals) / len(vals) if vals else None


def r2(x):
    return round(x + 1e-9, 2)


def r1(x):
    return round(x + 1e-9, 1)


def r4(x):
    return round(x + 1e-9, 4)


# ============ 3. 生成客服工单明细（附件01 源数据） ============
TICKETS = []   # dict rows
tid_seq = 0
for wk in WEEKS:
    k = wk["key"]
    n_valid = TICKET_VALID_TARGET[k]
    n_test = int(n_valid * 0.04)
    n_spam = int(n_valid * 0.03)
    n_total = n_valid + n_test + n_spam
    for i in range(n_total):
        tid_seq += 1
        tid = f"TK-{tid_seq:05d}"
        is_test = 1 if i < n_test else 0
        is_spam = 1 if (not is_test and i < n_test + n_spam) else 0
        ch = weighted_choice(RNG, CH_LIST, [TICKET_CH_W[k][c] for c in CH_LIST])
        cat = weighted_choice(RNG, CATS, CAT_W[k])
        created_utc = rand_dt_in_week(RNG, k)
        # 有效单：FRT/解决；测试/垃圾单也给时间戳但标记剔除
        mu, sd = FRT_PARAM[k][ch]
        frt_h = max(0.3, RNG.gauss(mu, sd))
        first_resp_utc = created_utc + timedelta(hours=frt_h)
        status = weighted_choice(RNG, ["已解决", "处理中", "已关闭"],
                                 list(STATUS_W[k]))
        resolved_utc = None
        if status == "已解决":
            res_h = max(0.5, RNG.gauss(RES_MEAN_H[k], RES_MEAN_H[k] * 0.45))
            resolved_utc = first_resp_utc + timedelta(hours=res_h)
        # 时间戳倒置噪声（~1.2% 有效单）：首响早于创建
        invert = (not is_test and not is_spam) and RNG.random() < 0.012
        if invert:
            created_utc, first_resp_utc = first_resp_utc, created_utc
            if resolved_utc is not None:
                resolved_utc = first_resp_utc + timedelta(hours=max(0.5, RNG.gauss(RES_MEAN_H[k], 4)))
        # MELI 渠道导出为墨西哥城本地时间（UTC-6）
        if CHANNELS[ch].get("mc_tz"):
            c_store, f_store = created_utc - timedelta(hours=6), first_resp_utc - timedelta(hours=6)
            r_store = (resolved_utc - timedelta(hours=6)) if resolved_utc else None
        else:
            c_store, f_store = created_utc, first_resp_utc
            r_store = resolved_utc
        TICKETS.append({
            "ticket_id": tid, "channel": ch, "category": cat,
            "created": c_store, "first_resp": f_store, "resolved": r_store,
            "status": status, "is_test": is_test, "is_spam": is_spam,
            "created_utc": created_utc, "first_resp_utc": first_resp_utc, "resolved_utc": resolved_utc,
        })

# ============ 4. 生成 NPS 调查（附件02 源数据） ============
NPS_RESP = []
resp_seq = 0
cust_seq = 10000
for wk in WEEKS:
    k = wk["key"]
    n_raw = NPS_RAW_TARGET[k]
    # 生成 unique customer 基础池 + 重复作答
    week_customers = []
    n_dup = int(n_raw * NPS_DUP_RATE)
    rows = []
    for i in range(n_raw):
        resp_seq += 1
        if i < n_dup and week_customers:
            cid = RNG.choice(week_customers)          # 重复客户，日期更晚
            submit = rand_dt_in_week(RNG, k)
        else:
            cust_seq += 1
            cid = f"C-{cust_seq}"
            week_customers.append(cid)
            submit = rand_dt_in_week(RNG, k)
        d, pa, p = NPS_W[k]
        u = RNG.random()
        if u < p:
            score = RNG.choice([9, 10])
        elif u < p + pa:
            score = RNG.choice([7, 8])
        else:
            score = RNG.choices([0, 1, 2, 3, 4, 5, 6], weights=[0.03, 0.05, 0.10, 0.20, 0.24, 0.22, 0.16], k=1)[0]
        ch = weighted_choice(RNG, CH_LIST, [TICKET_CH_W[k][c] for c in CH_LIST])
        rows.append({"resp_id": f"NPS-{resp_seq:04d}", "submit": submit, "channel": ch,
                     "customer_id": cid, "score": score, "week": k})
    # 周内去重：同一 customer_id 保留首次提交
    rows.sort(key=lambda r: (r["submit"], r["resp_id"]))
    seen = set()
    for r in rows:
        if r["customer_id"] in seen:
            r["dedup_drop"] = 1
        else:
            r["dedup_drop"] = 0
            seen.add(r["customer_id"])
    NPS_RESP.extend(rows)

# ============ 5. 生成 CSAT 评价（附件03 源数据） ============
CSAT_REC = []
csat_seq = 0
order_ref_seq = 700000
for wk in WEEKS:
    k = wk["key"]
    for src in ["工单结案回访", "妥投回访"]:
        n_raw = CSAT_RAW_TARGET[k][src]
        refs = []
        n_dup = int(n_raw * CSAT_DUP_RATE)
        w = CSAT_W[k][src]
        for i in range(n_raw):
            csat_seq += 1
            ev_date = rand_dt_in_week(RNG, k)
            if i < n_dup and refs:
                ref = RNG.choice(refs)
                # 重复评价：日期更晚（保留最新口径下先到的被覆盖）
                ev_date = min(ev_date + timedelta(days=RNG.randint(0, 2)),
                              datetime.strptime(wk["end"], "%Y-%m-%d") + timedelta(days=1) - timedelta(hours=1))
            else:
                order_ref_seq += 1
                ref = f"SO-{order_ref_seq}"
                refs.append(ref)
            score = RNG.choices([1, 2, 3, 4, 5], weights=w, k=1)[0]
            ch = weighted_choice(RNG, CH_LIST, [TICKET_CH_W[k][c] for c in CH_LIST])
            CSAT_REC.append({"rec_id": f"CS-{csat_seq:05d}", "eval_date": ev_date, "source": src,
                             "channel": ch, "order_ref": ref, "score": score, "week": k})
# 同关联单号去重保留最新（eval_date 最大，同日取 rec_id 大者）
CSAT_REC.sort(key=lambda r: (r["order_ref"], r["eval_date"], r["rec_id"]))
_latest = {}
for r in CSAT_REC:
    key = (r["order_ref"], r["source"])
    if key not in _latest or (r["eval_date"], r["rec_id"]) > (_latest[key]["eval_date"], _latest[key]["rec_id"]):
        _latest[key] = r
for r in CSAT_REC:
    r["dedup_drop"] = 0 if _latest[(r["order_ref"], r["source"])] is r else 1

# ============ 6. 生成订单履约明细（附件04 源数据） ============
ORDERS = []
ord_seq = 0
for wk in WEEKS:
    k = wk["key"]
    n = ORDER_TARGET[k]
    pw = ORD_CH_W[k]
    for i in range(n):
        ord_seq += 1
        order_date = rand_dt_in_week(RNG, k)
        ch = weighted_choice(RNG, CH_LIST, [pw[c] for c in CH_LIST])
        cat = weighted_choice(RNG, ORDER_CATS, ORDER_CAT_W)
        country = RNG.choice(COUNTRIES[ch])
        ccy = CHANNELS[ch]["ccy"]
        lo, hi = CAT_AMT[cat]
        cny_amt = RNG.uniform(lo, hi)
        local_amt = cny_amt / CHANNELS[ch]["fx"]
        amt_str = f"{local_amt:.0f}" if ccy in ("JPY", "MXN", "CNY") else f"{local_amt:.2f}"
        lo_d, hi_d = LEAD_DAYS[ch]
        lead = RNG.randint(lo_d, hi_d)
        promised = (order_date + timedelta(days=lead)).date()
        st_w = ORDER_STATUS_W[k]
        status = weighted_choice(RNG, ["已妥投", "运输中", "已取消"], list(st_w))
        delivered = None
        on_time = None
        exc = 0
        if status == "已妥投":
            # 准时判定：基础率 × 品类系数 × 渠道系数
            p_on = ONTIME_BASE[k]
            if cat == "大件出行":
                p_on -= 0.07
            elif cat == "家居":
                p_on -= 0.03
            if ch in ("Mercado Libre MX", "Amazon EU", "Amazon JP"):
                p_on -= 0.03
            p_on = min(0.99, max(0.5, p_on + RNG.uniform(-0.02, 0.02)))
            on_time = 1 if RNG.random() < p_on else 0
            delay = -RNG.randint(0, 2) if on_time else RNG.randint(1, 6)
            delivered = promised + timedelta(days=delay)
            # 妥投异常：破损/错发/丢件
            p_exc = EXC_BASE[k]
            if cat == "大件出行":
                p_exc *= 2.3
            elif cat == "家居":
                p_exc *= 1.5
            elif cat in ("耗材", "洗护个护"):
                p_exc *= 0.6
            if ch in ("Mercado Libre MX", "TikTok Shop US", "Amazon US"):
                p_exc *= 1.3
            elif ch in ("天猫官方旗舰店", "O2O 即时零售"):
                p_exc *= 0.7
            p_exc = min(0.20, p_exc)
            exc = 1 if RNG.random() < p_exc else 0
        ORDERS.append({
            "order_id": f"SO-{ord_seq:05d}", "order_date": order_date.date().isoformat(),
            "channel": ch, "country": country, "currency": ccy, "amount": amt_str,
            "items": RNG.randint(1, 3), "category": cat,
            "promised_date": promised.isoformat(), "status": status,
            "delivered_date": delivered.isoformat() if delivered else "",
            "on_time_flag": on_time, "exception_flag": exc, "week": k,
        })

# ============ 7. 生成退货退款明细（附件04 源数据） ============
RETURNS = []
ret_seq = 0
used_ret_orders = set()
for wk in WEEKS:
    k = wk["key"]
    n = RET_RAW_TARGET[k]
    for i in range(n):
        ret_seq += 1
        # ~5% 同订单同类型重复申请
        if i > 0 and RNG.random() < RET_DUP_RATE:
            dup_src = RNG.choice([r for r in RETURNS if r["week"] == k])
            order_id = dup_src["order_id"]
            rtype = dup_src["rtype"]
            apply_date = (datetime.strptime(dup_src["apply_date"], "%Y-%m-%d") +
                          timedelta(days=RNG.randint(1, 4))).date()
            if apply_date.isoformat() > wk["end"]:
                apply_date = datetime.strptime(wk["end"], "%Y-%m-%d").date()
        else:
            order_id = f"SO-R{ret_seq:05d}"
            used_ret_orders.add(order_id)
            rtype = weighted_choice(RNG, RET_TYPES, RET_TYPE_W[k])
            apply_date = rand_dt_in_week(RNG, k).date()
        # 状态：退货退款/仅退款可已拒绝；换货一般不拒绝
        if rtype == "换货":
            status = weighted_choice(RNG, ["已完成", "处理中", "运输中"], [0.60, 0.28, 0.12])
        else:
            status = weighted_choice(RNG, ["已完成", "处理中", "运输中", "已拒绝"],
                                     [RET_STATUS_W[s] for s in ["已完成", "处理中", "运输中", "已拒绝"]])
        reason = weighted_choice(RNG, list(RET_REASON_W[k].keys()), list(RET_REASON_W[k].values()))
        ch = weighted_choice(RNG, CH_LIST, [ORD_CH_W[k][c] for c in CH_LIST])
        cat = weighted_choice(RNG, ORDER_CATS, ORDER_CAT_W)
        ccy = CHANNELS[ch]["ccy"]
        lo, hi = RET_AMT[rtype]
        cny_amt = RNG.uniform(lo, hi) if hi > lo else 0.0
        local_amt = cny_amt / CHANNELS[ch]["fx"]
        amt_str = f"{local_amt:.0f}" if ccy in ("JPY", "MXN", "CNY") else f"{local_amt:.2f}"
        RETURNS.append({
            "return_id": f"RT-{ret_seq:05d}", "order_id": order_id, "apply_date": apply_date.isoformat(),
            "rtype": rtype, "status": status, "reason": reason,
            "channel": ch, "category": cat, "amount": amt_str, "currency": ccy,
            "week": week_of_date(apply_date.isoformat()) or "OUT",
        })
# 窗口外噪声申请（只允许落在 01-14~01-20 或 02-11~02-16 两个窗口外区间）
OUT_RANGES = [(datetime(2026, 1, 14), datetime(2026, 1, 20)),
              (datetime(2026, 2, 11), datetime(2026, 2, 16))]
for i in range(RET_OUT_TARGET):
    ret_seq += 1
    order_id = f"SO-R{ret_seq:05d}"
    rs, re_ = RNG.choice(OUT_RANGES)
    d = rs + timedelta(days=RNG.randint(0, (re_ - rs).days))
    rtype = weighted_choice(RNG, RET_TYPES, RET_TYPE_W_OUT)
    status = weighted_choice(RNG, ["已完成", "处理中", "运输中", "已拒绝"], [0.55, 0.25, 0.12, 0.08])
    ch = weighted_choice(RNG, CH_LIST, [0.14, 0.12, 0.06, 0.09, 0.10, 0.10, 0.20, 0.19])
    cat = weighted_choice(RNG, ORDER_CATS, ORDER_CAT_W)
    ccy = CHANNELS[ch]["ccy"]
    lo, hi = RET_AMT[rtype]
    cny_amt = RNG.uniform(lo, hi) if hi > lo else 0.0
    local_amt = cny_amt / CHANNELS[ch]["fx"]
    amt_str = f"{local_amt:.0f}" if ccy in ("JPY", "MXN", "CNY") else f"{local_amt:.2f}"
    RETURNS.append({
        "return_id": f"RT-{ret_seq:05d}", "order_id": order_id, "apply_date": d.date().isoformat(),
        "rtype": rtype, "status": status, "reason": "其他",
        "channel": ch, "category": cat, "amount": amt_str, "currency": ccy,
        "week": "OUT",
    })

# ============ 8. 指标聚合引擎（自下而上） ============
# 给工单打 week_key（按 created_utc 归属）
for t in TICKETS:
    t["week_key"] = week_of_date(t["created_utc"].date().isoformat()) or "OUT"


def ticket_metrics(k):
    wr = [t for t in TICKETS if t["week_key"] == k]
    raw = len(wr)
    valid = [t for t in wr if not t["is_test"] and not t["is_spam"]]
    n_test = sum(t["is_test"] for t in wr)
    n_spam = sum(t["is_spam"] for t in wr)
    # FRT 样本：有效 + 时间戳未倒置（first_resp_utc >= created_utc）
    frt_rows = [t for t in valid if t["first_resp_utc"] and t["first_resp_utc"] >= t["created_utc"]]
    frt_vals = [(t["first_resp_utc"] - t["created_utc"]).total_seconds() / 3600 for t in frt_rows]
    sla_pass = sum(1 for t, v in zip(frt_rows, frt_vals) if v <= CHANNELS[t["channel"]]["sla"])
    # 解决样本：status=已解决 且 时间戳未倒置 且 resolved>=first_resp
    res_rows = [t for t in valid if t["status"] == "已解决" and t["resolved_utc"]
                and t["first_resp_utc"] and t["first_resp_utc"] >= t["created_utc"]
                and t["resolved_utc"] >= t["first_resp_utc"]]
    res_vals = [(t["resolved_utc"] - t["first_resp_utc"]).total_seconds() / 3600 for t in res_rows]
    resolved_cnt = sum(1 for t in valid if t["status"] == "已解决")
    # 分渠道
    by_ch = {}
    for ch in CH_LIST:
        cr = [t for t in frt_rows if t["channel"] == ch]
        if not cr:
            continue
        cv = [(t["first_resp_utc"] - t["created_utc"]).total_seconds() / 3600 for t in cr]
        cp = sum(1 for v in cv if v <= CHANNELS[ch]["sla"])
        rr = [t for t in res_rows if t["channel"] == ch]
        rv = [(t["resolved_utc"] - t["first_resp_utc"]).total_seconds() / 3600 for t in rr]
        by_ch[ch] = {
            "tickets": sum(1 for t in valid if t["channel"] == ch),
            "frt_n": len(cv), "frt_mean": r2(mean(cv)), "frt_median": r2(median(cv)),
            "sla_rate": r1(len(cv) and cp / len(cv) * 100 or 0),
            "res_n": len(rv), "res_mean": r2(mean(rv)) if rv else None,
            "res_median": r2(median(rv)) if rv else None,
        }
    by_cat = {c: sum(1 for t in valid if t["category"] == c) for c in CATS}
    return {
        "raw": raw, "valid": len(valid), "test": n_test, "spam": n_spam,
        "frt_n": len(frt_vals), "frt_mean": r2(mean(frt_vals)), "frt_median": r2(median(frt_vals)),
        "frt_p90": r2(percentile(frt_vals, 0.9)),
        "sla_pass": sla_pass, "sla_rate": r1(sla_pass / len(frt_vals) * 100),
        "resolved_cnt": resolved_cnt, "res_n": len(res_vals),
        "res_mean": r2(mean(res_vals)), "res_median": r2(median(res_vals)),
        "resolve_rate": r1(resolved_cnt / len(valid) * 100),
        "by_channel": by_ch, "by_category": by_cat,
    }


def nps_metrics(k):
    wr = [r for r in NPS_RESP if r["week"] == k]
    valid = [r for r in wr if not r["dedup_drop"]]
    p = sum(1 for r in valid if r["score"] >= 9)
    pa = sum(1 for r in valid if 7 <= r["score"] <= 8)
    d = sum(1 for r in valid if r["score"] <= 6)
    n = len(valid)
    nps = round((p - d) / n * 100) if n else 0
    by_ch = {}
    for ch in CH_LIST:
        cr = [r for r in valid if r["channel"] == ch]
        if not cr:
            continue
        cp = sum(1 for r in cr if r["score"] >= 9)
        cd = sum(1 for r in cr if r["score"] <= 6)
        by_ch[ch] = {"n": len(cr), "nps": round((cp - cd) / len(cr) * 100)}
    return {"raw": len(wr), "valid": n, "promoters": p, "passives": pa, "detractors": d,
            "nps": nps, "by_channel": by_ch}


def csat_metrics(k):
    out = {}
    for src in ["工单结案回访", "妥投回访"]:
        wr = [r for r in CSAT_REC if r["week"] == k and r["source"] == src]
        valid = [r for r in wr if not r["dedup_drop"]]
        scores = [r["score"] for r in valid]
        dist = {s: sum(1 for x in scores if x == s) for s in range(1, 6)}
        out[src] = {"raw": len(wr), "valid": len(valid), "mean": r4(mean(scores)),
                    "dist": dist}
    return out


def order_metrics(k):
    wr = [o for o in ORDERS if o["week"] == k]
    total = len(wr)
    delivered = [o for o in wr if o["status"] == "已妥投"]
    nd = len(delivered)
    on_time = sum(1 for o in delivered if o["on_time_flag"] == 1)
    exc = sum(1 for o in delivered if o["exception_flag"] == 1)
    by_ch = {}
    for ch in CH_LIST:
        cr = [o for o in delivered if o["channel"] == ch]
        if not cr:
            continue
        cot = sum(1 for o in cr if o["on_time_flag"] == 1)
        cex = sum(1 for o in cr if o["exception_flag"] == 1)
        by_ch[ch] = {"orders": sum(1 for o in wr if o["channel"] == ch), "delivered": len(cr),
                     "ontime_rate": r1(cot / len(cr) * 100), "exc_rate": r1(cex / len(cr) * 100)}
    by_cat = {}
    for c in ORDER_CATS:
        cr = [o for o in delivered if o["category"] == c]
        if not cr:
            continue
        cot = sum(1 for o in cr if o["on_time_flag"] == 1)
        cex = sum(1 for o in cr if o["exception_flag"] == 1)
        by_cat[c] = {"delivered": len(cr), "ontime_rate": r1(cot / len(cr) * 100),
                     "exc_rate": r1(cex / len(cr) * 100)}
    return {"total": total, "delivered": nd, "on_time": on_time,
            "ontime_rate": r1(on_time / nd * 100) if nd else None,
            "exceptions": exc, "exc_rate": r1(exc / nd * 100) if nd else None,
            "by_channel": by_ch, "by_category": by_cat}


def return_metrics(k):
    # 仅窗口内申请
    wr = [r for r in RETURNS if r["week"] == k]
    ord_total = len([o for o in ORDERS if o["week"] == k])
    # 退货率：type=退货退款, status!=已拒绝, 按 order_id 去重（保留首次申请）
    rr = [r for r in wr if r["rtype"] == "退货退款" and r["status"] != "已拒绝"]
    rr.sort(key=lambda r: (r["order_id"], r["apply_date"], r["return_id"]))
    seen = set()
    ret_valid = []
    for r in rr:
        if r["order_id"] not in seen:
            seen.add(r["order_id"])
            ret_valid.append(r)
    # 换货率：type=换货 同口径
    xr = [r for r in wr if r["rtype"] == "换货" and r["status"] != "已拒绝"]
    xr.sort(key=lambda r: (r["order_id"], r["apply_date"], r["return_id"]))
    seenx = set()
    exc_valid = []
    for r in xr:
        if r["order_id"] not in seenx:
            seenx.add(r["order_id"])
            exc_valid.append(r)
    # 退款金额：type∈{退货退款,仅退款}, status=已完成, 按 order_id 去重，币种×汇率折CNY
    mr = [r for r in wr if r["rtype"] in ("退货退款", "仅退款") and r["status"] == "已完成"]
    mr.sort(key=lambda r: (r["order_id"], r["apply_date"], r["return_id"]))
    seenm = set()
    refund_cny = 0.0
    refund_by_ccy = defaultdict(float)
    refund_rows = []
    for r in mr:
        if r["order_id"] in seenm:
            continue
        seenm.add(r["order_id"])
        amt = float(r["amount"])
        cny = amt * CHANNELS[r["channel"]]["fx"]
        refund_cny += cny
        refund_by_ccy[r["currency"]] += cny
        refund_rows.append((r, cny))
    # 原因分布（退货退款有效口径）
    reason_dist = defaultdict(int)
    for r in ret_valid:
        reason_dist[r["reason"]] += 1
    by_ch_ret = defaultdict(int)
    for r in ret_valid:
        by_ch_ret[r["channel"]] += 1
    return {
        "apply_raw": len(wr),
        "retail_raw": len(rr), "retail_valid": len(ret_valid),
        "exchange_raw": len(xr), "exchange_valid": len(exc_valid),
        "refund_only_n": sum(1 for r in wr if r["rtype"] == "仅退款"),
        "return_rate": r1(len(ret_valid) / ord_total * 100),
        "exchange_rate": r1(len(exc_valid) / ord_total * 100),
        "refund_cny": round(refund_cny, 2),
        "refund_by_ccy": {c: round(v, 2) for c, v in refund_by_ccy.items()},
        "reason_dist": dict(reason_dist),
        "retail_by_channel": dict(by_ch_ret),
    }


TICKET_METRICS = {k: ticket_metrics(k) for k in [w["key"] for w in WEEKS]}
NPS_METRICS = {k: nps_metrics(k) for k in [w["key"] for w in WEEKS]}
CSAT_METRICS = {k: csat_metrics(k) for k in [w["key"] for w in WEEKS]}
ORDER_METRICS = {k: order_metrics(k) for k in [w["key"] for w in WEEKS]}
RETURN_METRICS = {k: return_metrics(k) for k in [w["key"] for w in WEEKS]}


def metric_value(key, k):
    """预警指标取值（百分比指标以 % 计）"""
    if key == "frt_mean":
        return TICKET_METRICS[k]["frt_mean"]
    if key == "sla_rate":
        return TICKET_METRICS[k]["sla_rate"]
    if key == "res_mean":
        return TICKET_METRICS[k]["res_mean"]
    if key == "resolve_rate":
        return TICKET_METRICS[k]["resolve_rate"]
    if key == "nps":
        return float(NPS_METRICS[k]["nps"])
    if key == "csat_ticket":
        return CSAT_METRICS[k]["工单结案回访"]["mean"]
    if key == "csat_deliver":
        return CSAT_METRICS[k]["妥投回访"]["mean"]
    if key == "ontime_rate":
        return ORDER_METRICS[k]["ontime_rate"]
    if key == "exc_rate":
        return ORDER_METRICS[k]["exc_rate"]
    if key == "return_rate":
        return RETURN_METRICS[k]["return_rate"]
    if key == "exchange_rate":
        return RETURN_METRICS[k]["exchange_rate"]
    raise KeyError(key)


ALERTS = []
for key, name, unit, thr, direction, focus in ALERT_RULES:
    vals = {k: metric_value(key, k) for k in ["W-1", "W0", "W+1"]}
    v = vals["W0"]
    breach = (v > thr) if direction == "<=" else (v < thr)
    prev_breach = ((vals["W-1"] > thr) if direction == "<=" else (vals["W-1"] < thr))
    next_breach = ((vals["W+1"] > thr) if direction == "<=" else (vals["W+1"] < thr))
    ALERTS.append({"key": key, "name": name, "unit": unit, "threshold": thr,
                   "direction": direction, "focus_week": focus,
                   "values": vals, "w0_breach": breach,
                   "w_prev_breach": prev_breach, "w_next_breach": next_breach,
                   "delta_prev": round(v - vals["W-1"], 3),
                   "delta_next": round(v - vals["W+1"], 3)})

# ============ 9. 归因聚合 ============
# 工单问题分类：W0 vs 对照周均值占比变化
CAT_SHARE = {}
for k in ["W-1", "W0", "W+1"]:
    tot = sum(TICKET_METRICS[k]["by_category"].values())
    CAT_SHARE[k] = {c: TICKET_METRICS[k]["by_category"][c] / tot for c in CATS}
ctrl_share = {c: (CAT_SHARE["W-1"][c] + CAT_SHARE["W+1"][c]) / 2 for c in CATS}
CAT_DELTA = sorted(((c, CAT_SHARE["W0"][c] - ctrl_share[c]) for c in CATS),
                   key=lambda x: -x[1])
# 渠道工单量占比变化
CH_TICKET_N = {k: sum(TICKET_METRICS[k]["by_channel"][ch]["tickets"] for ch in CH_LIST)
               for k in ["W-1", "W0", "W+1"]}
CH_SHARE = {k: {ch: TICKET_METRICS[k]["by_channel"][ch]["tickets"] / CH_TICKET_N[k] for ch in CH_LIST}
            for k in ["W-1", "W0", "W+1"]}
ctrl_ch = {ch: (CH_SHARE["W-1"][ch] + CH_SHARE["W+1"][ch]) / 2 for ch in CH_LIST}
CH_DELTA = sorted(((ch, CH_SHARE["W0"][ch] - ctrl_ch[ch]) for ch in CH_LIST),
                  key=lambda x: -x[1])
# 退货原因 W0 vs 对照
RS_W0 = RETURN_METRICS["W0"]["reason_dist"]
RS_CTRL = defaultdict(int)
for k in ["W-1", "W+1"]:
    for r_, n_ in RETURN_METRICS[k]["reason_dist"].items():
        RS_CTRL[r_] += n_
RS_CTRL_TOT = sum(RS_CTRL.values())
RS_W0_TOT = sum(RS_W0.values())
REASON_DELTA = sorted(
    ((r, RS_W0.get(r, 0) / RS_W0_TOT - RS_CTRL.get(r, 0) / RS_CTRL_TOT) for r in set(RS_W0) | set(RS_CTRL)),
    key=lambda x: -x[1])
# 品类履约：W0 vs 对照 准时妥投率/异常率
CAT_ONTIME = {}
for c in ORDER_CATS:
    vals = {}
    for k in ["W-1", "W0", "W+1"]:
        m = ORDER_METRICS[k]["by_category"].get(c)
        vals[k] = m["ontime_rate"] if m else None
    CAT_ONTIME[c] = vals
# NPS 渠道降幅
NPS_CH_DELTA = sorted(
    ((ch, NPS_METRICS["W0"]["by_channel"].get(ch, {}).get("nps", 0)
      - (NPS_METRICS["W-1"]["by_channel"].get(ch, {}).get("nps", 0)
         + NPS_METRICS["W+1"]["by_channel"].get(ch, {}).get("nps", 0)) / 2)
     for ch in CH_LIST), key=lambda x: x[1])

# ============ 10. 写 5 份输入附件 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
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


DT_FMT = "yyyy-mm-dd hh:mm"
DATE_FMT = "yyyy-mm-dd"

# --- 附件01：客服工单导出 ---
wb1 = openpyxl.Workbook()
ws = wb1.active
ws.title = "口径说明"
write_title(ws, "附件01 · 棉朵BloomBaby 2026年货节客服工单导出（2026-01-21~02-10）", 6)
r = put_note(ws, 3, "覆盖三个互斥7天窗口：前对照周2026-01-21~01-27、活动周2026-01-28~02-03、后对照周2026-02-04~02-10（均含首尾，按UTC自然日归属）。")
r = put_note(ws, r, "时间戳口径：除 Mercado Libre MX 渠道外，全部渠道工单时间戳为 UTC；MELI 渠道由墨西哥城本地时间（UTC-6）导出，统计前须统一 +6h 换算为 UTC 再归属窗口与计算时效。")
r = put_note(ws, r, "字段说明：is_test=1 为接口联调测试单，is_spam=1 为垃圾邮件自动归档单，两者均不计入有效工单；status∈{已解决,处理中,已关闭}；已关闭=超时未解决自动关闭。")

ws1 = wb1.create_sheet("工单明细")
rows = []
for t in sorted(TICKETS, key=lambda x: x["ticket_id"]):
    rows.append([t["ticket_id"], t["channel"], t["category"], fmt_dt(t["created"]),
                 fmt_dt(t["first_resp"]), fmt_dt(t["resolved"]) if t["resolved"] else "",
                 t["status"], t["is_test"], t["is_spam"]])
put_table(ws1, 1,
          ["工单号", "渠道", "问题分类", "创建时间", "首次响应时间", "解决时间", "状态", "is_test", "is_spam"],
          rows, fmts={4: DT_FMT, 5: DT_FMT, 6: DT_FMT},
          widths=[11, 20, 18, 18, 18, 18, 10, 8, 8])
wb1.save(os.path.join(ATT, "附件01_客服工单导出.xlsx"))

# --- 附件02：NPS 调查 ---
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = "口径说明"
write_title(ws, "附件02 · 棉朵BloomBaby 2026年货节 NPS 调查原始数据（3周窗口）", 6)
r = put_note(ws, 3, "统计窗口同附件01三周口径；submit_date 为客户提交日期（UTC 自然日）。")
r = put_note(ws, r, "NPS 口径：评分 0-10 整数；Promoters=9-10 分，Passive=7-8 分，Detractors=0-6 分；NPS=(Promoters%-Detractors%)。")
r = put_note(ws, r, "去重口径：同一 customer_id 在同一统计周内多次作答仅保留首次提交（按 submit 时间、同日按 resp_id 升序判定首次）；跨周重复作答各周独立计入。")

ws2 = wb2.create_sheet("NPS明细")
rows = [[x["resp_id"], x["submit"].strftime("%Y-%m-%d %H:%M"), x["channel"],
         x["customer_id"], x["score"]] for x in sorted(NPS_RESP, key=lambda x: x["resp_id"])]
put_table(ws2, 1, ["回执编号", "提交时间", "渠道", "客户ID", "推荐评分(0-10)"], rows,
          fmts={2: DT_FMT, 5: "0"}, widths=[12, 18, 20, 12, 14])
wb2.save(os.path.join(ATT, "附件02_NPS调查原始数据.xlsx"))

# --- 附件03：CSAT 评价 ---
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = "口径说明"
write_title(ws, "附件03 · 棉朵BloomBaby 2026年货节 CSAT 评价记录（3周窗口）", 6)
r = put_note(ws, 3, "两个评价来源不得混合统计：工单结案回访=服务结束后1天内回访；妥投回访=签收后48h内回访，度量对象不同。")
r = put_note(ws, r, "评分 1-5 分整数；同一 order_ref 在同一来源内重复评价时保留最新一条（eval_date 最大，同行取 rec_id 大者）。")

ws3 = wb3.create_sheet("CSAT明细")
rows = [[x["rec_id"], x["eval_date"].strftime("%Y-%m-%d %H:%M"), x["source"], x["channel"],
         x["order_ref"], x["score"]] for x in sorted(CSAT_REC, key=lambda x: x["rec_id"])]
put_table(ws3, 1, ["记录编号", "评价时间", "来源", "渠道", "关联单号", "满意度评分(1-5)"], rows,
          fmts={2: DT_FMT, 6: "0"}, widths=[12, 18, 14, 20, 12, 14])
wb3.save(os.path.join(ATT, "附件03_CSAT评价记录.xlsx"))

# --- 附件04：订单履约 + 退货退款（双 sheet） ---
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = "口径说明"
write_title(ws, "附件04 · 棉朵BloomBaby 2026年货节订单履约与退货退款数据", 6)
r = put_note(ws, 3, "订单明细 sheet 覆盖三周窗口全部订单；promised_date=承诺妥投日，delivered_date=实际妥投日（仅已妥投单有值）。")
r = put_note(ws, r, "退货退款明细 sheet 的 apply_date 为申请日期；含窗口外申请噪声记录（2026-01-14~02-16 中落在窗口外的日期），统计时必须按窗口过滤。")
r = put_note(ws, r, "币种与汇率：USD/CNY=7.10、EUR/CNY=7.80、JPY/CNY=0.048、MXN/CNY=0.41、CNY=1；退款金额按币种×汇率折 CNY。")

ws4a = wb4.create_sheet("订单履约明细")
rows = [[o["order_id"], o["order_date"], o["channel"], o["country"], o["currency"],
         o["amount"], o["items"], o["category"], o["promised_date"], o["status"],
         o["delivered_date"], "" if o["delivered_date"] == "" else ("是" if o["on_time_flag"] else "否"),
         "是" if o["exception_flag"] else "否"] for o in ORDERS]
put_table(ws4a, 1,
          ["订单号", "下单日期", "渠道", "国家", "币种", "金额", "件数", "品类",
           "承诺妥投日", "履约状态", "实际妥投日", "是否准时妥投", "签收异常标记"],
          rows, fmts={2: DATE_FMT, 9: DATE_FMT, 11: DATE_FMT, 6: "#,##0.00"},
          widths=[11, 12, 20, 8, 8, 10, 6, 10, 12, 10, 12, 12, 12])

ws4b = wb4.create_sheet("退货退款明细")
rows = [[x["return_id"], x["order_id"], x["apply_date"], x["rtype"], x["status"],
         x["reason"], x["channel"], x["category"], x["amount"], x["currency"]]
        for x in sorted(RETURNS, key=lambda x: x["return_id"])]
put_table(ws4b, 1,
          ["退货单号", "关联订单号", "申请日期", "类型", "状态", "原因", "渠道", "品类", "金额", "币种"],
          rows, fmts={3: DATE_FMT, 9: "#,##0.00"},
          widths=[11, 12, 12, 10, 10, 10, 20, 10, 10, 8])
wb4.save(os.path.join(ATT, "附件04_订单履约与退货退款数据.xlsx"))

# --- 附件05：指标口径与预警阈值 ---
wb5 = openpyxl.Workbook()
ws = wb5.active
ws.title = "口径说明"
write_title(ws, "附件05 · 2026年货节 CX 指标口径、预警阈值与验收标准", 6)

ws5a = wb5.create_sheet("指标口径")
caliber_rows = [
    ["K-001", "统计窗口", "三个互斥7天窗口（含首尾，UTC自然日）：W-1前对照周2026-01-21~01-27；W0活动周2026-01-28~02-03；W+1后对照周2026-02-04~02-10。归属字段：工单=创建时间(UTC)、NPS=提交时间、CSAT=评价时间、订单=下单日期、退货=申请日期。"],
    ["K-002", "工单有效性", "剔除 is_test=1 测试单与 is_spam=1 垃圾邮件；两者不计入任何工单指标分子分母。已关闭=超时未解决自动关闭，不计入解决时长样本。"],
    ["K-003", "MELI时区换算", "Mercado Libre MX 渠道工单时间戳为墨西哥城本地时间（UTC-6），须 +6h 换算 UTC 后再归属窗口与计算 FRT/解决时长；其余渠道已为 UTC。"],
    ["K-004", "FRT", "首次响应时长=首次响应时间-创建时间（小时）；样本=有效工单中时间戳未倒置（首响>=创建）者；报告均值/中位数/P90。"],
    ["K-005", "首响达标率", "分母=FRT样本数；达标=FRT<=该渠道SLA（见渠道SLA表）；整体达标率=全部达标单/全部FRT样本。"],
    ["K-006", "解决时长", "仅 status=已解决 且 解决时间>=首次响应时间 的工单；解决时长=解决时间-首次响应时间（小时）；报告均值/中位数。"],
    ["K-007", "解决率", "已解决工单数 / 有效工单数（不含测试/垃圾单）。处理中与已关闭均计入分母。"],
    ["K-008", "NPS", "评分0-10整数；Promoters=9-10、Passive=7-8、Detractors=0-6；NPS=(P%-D%)取整；分母=周内去重后有效样本（同一customer_id周内仅保留首次提交）。"],
    ["K-009", "CSAT", "评分1-5整数；两个来源（工单结案回访/妥投回访）分来源统计不混合；同一 order_ref 同来源重复评价保留最新一条。"],
    ["K-010", "准时妥投率", "分母=已妥投订单；达标=实际妥投日<=承诺妥投日；运输中与已取消订单不计入分母。"],
    ["K-011", "妥投异常率", "分母=已妥投订单；分子=已妥投且签收异常标记=是（破损/错发/丢件）。"],
    ["K-012", "退货率", "分子=申请日期∈窗口、type=退货退款、status≠已拒绝、按order_id去重（保留首次申请）的订单数；分母=当周全部订单数；仅退款不计入退货率。"],
    ["K-013", "换货率", "同K-012口径，type=换货。"],
    ["K-014", "退款金额", "type∈{退货退款,仅退款}、status=已完成、申请日期∈窗口、按order_id去重；金额按币种×附件05汇率折CNY加总。"],
    ["K-015", "预警判定", "对活动周W0逐项与预警阈值表比较：上限指标（≤阈值为达标）与下限指标（≥阈值为达标）；W0不达标即记「预警」并须专项归因；W-1/W+1同步判定作对照。"],
    ["K-016", "差异分析", "活动周指标与两个对照周（W-1、W+1）的差值、差异率及方向；分渠道/分问题分类/分品类/分退货原因下钻定位结构性变化。"],
]
put_table(ws5a, 1, ["口径编号", "口径项", "权威定义"], caliber_rows,
          widths=[10, 16, 110])

ws5b = wb5.create_sheet("渠道SLA与币种")
ch_rows = [[ch, CHANNELS[ch]["sla"], CHANNELS[ch]["ccy"], CHANNELS[ch]["fx"],
            "墨西哥城时间UTC-6需+6h换算" if CHANNELS[ch].get("mc_tz") else "UTC"]
           for ch in CH_LIST]
put_table(ws5b, 1, ["渠道", "首响SLA(小时)", "结算币种", "折算CNY汇率", "时间戳口径"], ch_rows,
          widths=[20, 14, 10, 14, 30])

ws5c = wb5.create_sheet("预警阈值")
al_rows = [[i + 1, name, unit, thr, direction,
            "≤阈值为达标（超限预警）" if direction == "<=" else "≥阈值为达标（跌破预警）",
            "活动周W0=2026-01-28~02-03"]
           for i, (_, name, unit, thr, direction, _) in enumerate(ALERT_RULES)]
put_table(ws5c, 1, ["序号", "监控指标", "单位", "预警阈值", "判定方向", "判定说明", "适用窗口"],
          al_rows, fmts={4: "0.00"}, widths=[6, 20, 8, 12, 26, 24, 22])
wb5.save(os.path.join(ATT, "附件05_指标口径与预警阈值.xlsx"))

# ============ 11. 写交付物（多 Sheet + 真实公式） ============
wb_del = openpyxl.Workbook()
# Sheet1 指标总览
ws1 = wb_del.active
ws1.title = "指标总览"
write_title(ws1, "2026年货节 CX 指标周度监控总览（W-1前对照周 / W0活动周 / W+1后对照周）", 10)
hdr = ["指标", "单位", "W-1前对照周", "W0活动周", "W+1后对照周",
       "活动周vs前周差", "活动周vs后周差", "预警阈值", "判定方向", "W0预警判定"]
put_table(ws1, 3, hdr, [], widths=[22, 8, 14, 14, 14, 16, 16, 12, 10, 12])
ov_rows = [
    ("有效工单量", "单", TICKET_METRICS["W-1"]["valid"], TICKET_METRICS["W0"]["valid"], TICKET_METRICS["W+1"]["valid"], None),
    ("FRT均值", "小时", TICKET_METRICS["W-1"]["frt_mean"], TICKET_METRICS["W0"]["frt_mean"], TICKET_METRICS["W+1"]["frt_mean"], "frt_mean"),
    ("FRT中位数", "小时", TICKET_METRICS["W-1"]["frt_median"], TICKET_METRICS["W0"]["frt_median"], TICKET_METRICS["W+1"]["frt_median"], None),
    ("FRT P90", "小时", TICKET_METRICS["W-1"]["frt_p90"], TICKET_METRICS["W0"]["frt_p90"], TICKET_METRICS["W+1"]["frt_p90"], None),
    ("首次响应达标率", "%", TICKET_METRICS["W-1"]["sla_rate"], TICKET_METRICS["W0"]["sla_rate"], TICKET_METRICS["W+1"]["sla_rate"], "sla_rate"),
    ("解决时长均值", "小时", TICKET_METRICS["W-1"]["res_mean"], TICKET_METRICS["W0"]["res_mean"], TICKET_METRICS["W+1"]["res_mean"], "res_mean"),
    ("解决时长中位数", "小时", TICKET_METRICS["W-1"]["res_median"], TICKET_METRICS["W0"]["res_median"], TICKET_METRICS["W+1"]["res_median"], None),
    ("工单解决率", "%", TICKET_METRICS["W-1"]["resolve_rate"], TICKET_METRICS["W0"]["resolve_rate"], TICKET_METRICS["W+1"]["resolve_rate"], "resolve_rate"),
    ("NPS有效样本", "份", NPS_METRICS["W-1"]["valid"], NPS_METRICS["W0"]["valid"], NPS_METRICS["W+1"]["valid"], None),
    ("NPS", "分", NPS_METRICS["W-1"]["nps"], NPS_METRICS["W0"]["nps"], NPS_METRICS["W+1"]["nps"], "nps"),
    ("CSAT-工单结案回访", "分/5", CSAT_METRICS["W-1"]["工单结案回访"]["mean"], CSAT_METRICS["W0"]["工单结案回访"]["mean"], CSAT_METRICS["W+1"]["工单结案回访"]["mean"], "csat_ticket"),
    ("CSAT-妥投回访", "分/5", CSAT_METRICS["W-1"]["妥投回访"]["mean"], CSAT_METRICS["W0"]["妥投回访"]["mean"], CSAT_METRICS["W+1"]["妥投回访"]["mean"], "csat_deliver"),
    ("订单量", "单", ORDER_METRICS["W-1"]["total"], ORDER_METRICS["W0"]["total"], ORDER_METRICS["W+1"]["total"], None),
    ("已妥投订单", "单", ORDER_METRICS["W-1"]["delivered"], ORDER_METRICS["W0"]["delivered"], ORDER_METRICS["W+1"]["delivered"], None),
    ("准时妥投率", "%", ORDER_METRICS["W-1"]["ontime_rate"], ORDER_METRICS["W0"]["ontime_rate"], ORDER_METRICS["W+1"]["ontime_rate"], "ontime_rate"),
    ("妥投异常率", "%", ORDER_METRICS["W-1"]["exc_rate"], ORDER_METRICS["W0"]["exc_rate"], ORDER_METRICS["W+1"]["exc_rate"], "exc_rate"),
    ("退货率", "%", RETURN_METRICS["W-1"]["return_rate"], RETURN_METRICS["W0"]["return_rate"], RETURN_METRICS["W+1"]["return_rate"], "return_rate"),
    ("换货率", "%", RETURN_METRICS["W-1"]["exchange_rate"], RETURN_METRICS["W0"]["exchange_rate"], RETURN_METRICS["W+1"]["exchange_rate"], "exchange_rate"),
    ("退款金额", "CNY元", RETURN_METRICS["W-1"]["refund_cny"], RETURN_METRICS["W0"]["refund_cny"], RETURN_METRICS["W+1"]["refund_cny"], None),
]
alert_by_key = {a["key"]: a for a in ALERTS}
r = 4
for name, unit, v1, v0, v2, akey in ov_rows:
    ws1.cell(row=r, column=1, value=name)
    ws1.cell(row=r, column=2, value=unit)
    ws1.cell(row=r, column=3, value=v1)
    ws1.cell(row=r, column=4, value=v0)
    ws1.cell(row=r, column=5, value=v2)
    # 差值公式
    ws1.cell(row=r, column=6, value=f"=D{r}-C{r}")
    ws1.cell(row=r, column=7, value=f"=D{r}-E{r}")
    if akey:
        a = alert_by_key[akey]
        ws1.cell(row=r, column=8, value=a["threshold"])
        ws1.cell(row=r, column=9, value="≤阈值" if a["direction"] == "<=" else "≥阈值")
        ws1.cell(row=r, column=10,
                 value=f'=IF(D{r}{"<=" if a["direction"] == "<=" else ">="}H{r},"达标","预警")')
    r += 1
for row in ws1.iter_rows(min_row=4, max_row=r - 1, min_col=3, max_col=7):
    for c in row:
        c.number_format = "#,##0.00"

# Sheet2 工单时效明细
ws2 = wb_del.create_sheet("工单时效明细")
write_title(ws2, "客服工单时效分渠道/分分类明细（有效工单口径）", 10)
put_table(ws2, 3,
          ["渠道", "统计周", "有效工单量", "FRT样本", "FRT均值(h)", "FRT中位数(h)",
           "首响达标率(%)", "解决样本", "解决时长均值(h)", "解决时长中位数(h)"],
          [], widths=[20, 9, 11, 9, 11, 13, 13, 10, 15, 15])
r = 4
for ch in CH_LIST:
    for wk in WEEKS:
        k = wk["key"]
        m = TICKET_METRICS[k]["by_channel"].get(ch)
        if not m:
            continue
        ws2.cell(row=r, column=1, value=ch)
        ws2.cell(row=r, column=2, value=k)
        ws2.cell(row=r, column=3, value=m["tickets"])
        ws2.cell(row=r, column=4, value=m["frt_n"])
        ws2.cell(row=r, column=5, value=m["frt_mean"])
        ws2.cell(row=r, column=6, value=m["frt_median"])
        ws2.cell(row=r, column=7, value=m["sla_rate"])
        ws2.cell(row=r, column=8, value=m["res_n"])
        ws2.cell(row=r, column=9, value=m["res_mean"] if m["res_mean"] is not None else "")
        ws2.cell(row=r, column=10, value=m["res_median"] if m["res_median"] is not None else "")
        r += 1
r += 1
ws2.cell(row=r, column=1, value="问题分类分布（有效工单数 / 占比%）").font = TITLE_FONT
r += 1
put_table(ws2, r,
          ["问题分类", "W-1数量", "W-1占比%", "W0数量", "W0占比%", "W+1数量", "W+1占比%", "W0-对照占比差(pct)"],
          [[c,
            TICKET_METRICS["W-1"]["by_category"][c],
            round(CAT_SHARE["W-1"][c] * 100, 2),
            TICKET_METRICS["W0"]["by_category"][c],
            round(CAT_SHARE["W0"][c] * 100, 2),
            TICKET_METRICS["W+1"]["by_category"][c],
            round(CAT_SHARE["W+1"][c] * 100, 2),
            round((CAT_SHARE["W0"][c] - ctrl_share[c]) * 100, 2)]
           for c in CATS],
          widths=[20, 11, 11, 11, 11, 11, 11, 18])

# Sheet3 调查指标
ws3 = wb_del.create_sheet("调查指标")
write_title(ws3, "NPS 与 CSAT 周度调查指标", 9)
put_table(ws3, 3,
          ["周次", "NPS原始回执", "NPS有效样本", "Promoters(9-10)", "Passive(7-8)",
           "Detractors(0-6)", "NPS(分)", "Promoter占比%", "Detractor占比%"],
          [[wk["key"], NPS_METRICS[wk["key"]]["raw"], NPS_METRICS[wk["key"]]["valid"],
            NPS_METRICS[wk["key"]]["promoters"], NPS_METRICS[wk["key"]]["passives"],
            NPS_METRICS[wk["key"]]["detractors"], NPS_METRICS[wk["key"]]["nps"],
            round(NPS_METRICS[wk["key"]]["promoters"] / NPS_METRICS[wk["key"]]["valid"] * 100, 2),
            round(NPS_METRICS[wk["key"]]["detractors"] / NPS_METRICS[wk["key"]]["valid"] * 100, 2)]
           for wk in WEEKS],
          widths=[8, 13, 12, 15, 12, 15, 10, 14, 14])
r = 8
ws3.cell(row=r, column=1, value="CSAT 分来源统计（不混合）").font = TITLE_FONT
r += 1
put_table(ws3, r,
          ["周次", "来源", "原始记录", "有效样本", "均值(1-5)", "5分占比%", "4分占比%", "≤3分占比%"],
          [[wk["key"], src, CSAT_METRICS[wk["key"]][src]["raw"], CSAT_METRICS[wk["key"]][src]["valid"],
            CSAT_METRICS[wk["key"]][src]["mean"],
            round(CSAT_METRICS[wk["key"]][src]["dist"][5] / CSAT_METRICS[wk["key"]][src]["valid"] * 100, 2),
            round(CSAT_METRICS[wk["key"]][src]["dist"][4] / CSAT_METRICS[wk["key"]][src]["valid"] * 100, 2),
            round(sum(CSAT_METRICS[wk["key"]][src]["dist"][s] for s in (1, 2, 3)) / CSAT_METRICS[wk["key"]][src]["valid"] * 100, 2)]
           for wk in WEEKS for src in ["工单结案回访", "妥投回访"]],
          widths=[8, 14, 10, 10, 11, 10, 10, 11])

# Sheet4 履约退货指标
ws4 = wb_del.create_sheet("履约退货指标")
write_title(ws4, "订单履约与退货退款周度指标", 11)
put_table(ws4, 3,
          ["周次", "订单量", "已妥投", "运输中", "已取消", "准时妥投数", "准时妥投率(%)",
           "妥投异常数", "妥投异常率(%)", "退货率(%)", "换货率(%)", "退款金额(CNY)"],
          [], widths=[8, 9, 9, 9, 9, 11, 13, 11, 13, 10, 10, 15])
r = 4
for wk in WEEKS:
    k = wk["key"]
    om = ORDER_METRICS[k]
    rm = RETURN_METRICS[k]
    # 运输中/已取消 计数
    st_cnt = defaultdict(int)
    for o in ORDERS:
        if o["week"] == k:
            st_cnt[o["status"]] += 1
    ws4.cell(row=r, column=1, value=k)
    ws4.cell(row=r, column=2, value=om["total"])
    ws4.cell(row=r, column=3, value=om["delivered"])
    ws4.cell(row=r, column=4, value=st_cnt["运输中"])
    ws4.cell(row=r, column=5, value=st_cnt["已取消"])
    ws4.cell(row=r, column=6, value=om["on_time"])
    ws4.cell(row=r, column=7, value=om["ontime_rate"])
    ws4.cell(row=r, column=8, value=om["exceptions"])
    ws4.cell(row=r, column=9, value=om["exc_rate"])
    ws4.cell(row=r, column=10, value=rm["return_rate"])
    ws4.cell(row=r, column=11, value=rm["exchange_rate"])
    ws4.cell(row=r, column=12, value=rm["refund_cny"])
    r += 1
# SUM 公式合计行
ws4.cell(row=r, column=1, value="三周合计")
for col in range(2, 9):
    L = get_column_letter(col)
    ws4.cell(row=r, column=col, value=f"=SUM({L}4:{L}{r-1})")
ws4.cell(row=r, column=12, value=f"=SUM(L4:L{r-1})")

# Sheet5 预警判定与归因
ws5 = wb_del.create_sheet("预警判定与归因")
write_title(ws5, "活动周预警阈值判定与专项归因", 9)
put_table(ws5, 3,
          ["序号", "监控指标", "单位", "W-1", "W0活动周", "W+1", "预警阈值", "判定方向", "W0判定"],
          [[i + 1, a["name"], a["unit"], a["values"]["W-1"], a["values"]["W0"], a["values"]["W+1"],
            a["threshold"], "≤" if a["direction"] == "<=" else "≥",
            "预警" if a["w0_breach"] else "达标"]
           for i, a in enumerate(ALERTS)],
          fmts={4: "0.00", 5: "0.00", 6: "0.00", 7: "0.00"},
          widths=[6, 20, 8, 10, 11, 10, 10, 9, 9])
# W0判定列改为真实公式（E=W0值 vs G=阈值）
for i, a in enumerate(ALERTS):
    rr = 4 + i
    op = "<=" if a["direction"] == "<=" else ">="
    ws5.cell(row=rr, column=9, value=f'=IF(E{rr}{op}G{rr},"达标","预警")')
breach_n = sum(1 for a in ALERTS if a["w0_breach"])
ws5.cell(row=16, column=1,
         value=f"活动周W0预警触发：{breach_n}/{len(ALERTS)}项指标跌破/超限阈值，按K-015触发专项归因；"
               f"其中W-1已预警{sum(1 for a in ALERTS if a['w_prev_breach'])}项、W+1预警{sum(1 for a in ALERTS if a['w_next_breach'])}项。")

r = 18
ws5.cell(row=r, column=1, value="归因一：工单问题分类占比变化（W0 vs 对照周均值，pct）").font = TITLE_FONT
r += 1
put_table(ws5, r,
          ["问题分类", "W-1占比%", "W0占比%", "W+1占比%", "对照均值%", "W0-对照差(pct)"],
          [[c, round(CAT_SHARE["W-1"][c] * 100, 2), round(CAT_SHARE["W0"][c] * 100, 2),
            round(CAT_SHARE["W+1"][c] * 100, 2), round(ctrl_share[c] * 100, 2),
            round((CAT_SHARE["W0"][c] - ctrl_share[c]) * 100, 2)] for c in CATS],
          widths=[20, 11, 11, 11, 12, 16])

r += len(CATS) + 2
ws5.cell(row=r, column=1, value="归因二：渠道工单量占比变化（W0 vs 对照周均值，pct）").font = TITLE_FONT
r += 1
put_table(ws5, r,
          ["渠道", "W-1占比%", "W0占比%", "W+1占比%", "对照均值%", "W0-对照差(pct)"],
          [[ch, round(CH_SHARE["W-1"][ch] * 100, 2), round(CH_SHARE["W0"][ch] * 100, 2),
            round(CH_SHARE["W+1"][ch] * 100, 2), round(ctrl_ch[ch] * 100, 2),
            round((CH_SHARE["W0"][ch] - ctrl_ch[ch]) * 100, 2)] for ch in CH_LIST],
          widths=[20, 11, 11, 11, 12, 16])

r += len(CH_LIST) + 2
ws5.cell(row=r, column=1, value="归因三：品类履约与异常率（W0 vs 对照周）").font = TITLE_FONT
r += 1
put_table(ws5, r,
          ["品类", "W-1准时妥投率%", "W0准时妥投率%", "W+1准时妥投率%", "W-1异常率%", "W0异常率%", "W+1异常率%"],
          [[c, CAT_ONTIME[c]["W-1"], CAT_ONTIME[c]["W0"], CAT_ONTIME[c]["W+1"],
            ORDER_METRICS["W-1"]["by_category"].get(c, {}).get("exc_rate", ""),
            ORDER_METRICS["W0"]["by_category"].get(c, {}).get("exc_rate", ""),
            ORDER_METRICS["W+1"]["by_category"].get(c, {}).get("exc_rate", "")] for c in ORDER_CATS],
          widths=[10, 15, 15, 15, 12, 12, 12])

r += len(ORDER_CATS) + 2
ws5.cell(row=r, column=1, value="归因四：退货原因占比变化（W0 vs 对照周合计，pct）").font = TITLE_FONT
r += 1
put_table(ws5, r,
          ["退货原因", "W-1占比%", "W0占比%", "W+1占比%", "对照合计占比%", "W0-对照差(pct)"],
          [[rs,
            round(RETURN_METRICS["W-1"]["reason_dist"].get(rs, 0) / max(1, sum(RETURN_METRICS["W-1"]["reason_dist"].values())) * 100, 2),
            round(RS_W0.get(rs, 0) / RS_W0_TOT * 100, 2),
            round(RETURN_METRICS["W+1"]["reason_dist"].get(rs, 0) / max(1, sum(RETURN_METRICS["W+1"]["reason_dist"].values())) * 100, 2),
            round(RS_CTRL.get(rs, 0) / RS_CTRL_TOT * 100, 2),
            round((RS_W0.get(rs, 0) / RS_W0_TOT - RS_CTRL.get(rs, 0) / RS_CTRL_TOT) * 100, 2)]
           for rs in sorted(set(RS_W0) | set(RS_CTRL), key=lambda x: -RS_W0.get(x, 0))],
          widths=[12, 11, 11, 11, 14, 16])

del_path = os.path.join(DEL, "2026年货节CX指标周度监控与预警归因报告.xlsx")
wb_del.save(del_path)

# ============ 12. 独立回读验证（从落盘 xlsx 复算关键指标） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_客服工单导出.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_NPS调查原始数据.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_CSAT评价记录.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_订单履约与退货退款数据.xlsx"), data_only=True)

    # 工单：从落盘明细重算 W0 指标
    tk = list(w1["工单明细"].iter_rows(min_row=2, values_only=True))
    assert len(tk) == len(TICKETS)
    # 重建与生成一致的 week_key（含 MELI +6h）
    def tk_week(created_str, ch):
        dt = datetime.strptime(created_str, "%Y-%m-%d %H:%M")
        if CHANNELS[ch].get("mc_tz"):
            dt = dt + timedelta(hours=6)
        return week_of_date(dt.date().isoformat())
    def tk_frt(t):
        c = datetime.strptime(t[3], "%Y-%m-%d %H:%M")
        f = datetime.strptime(t[4], "%Y-%m-%d %H:%M")
        if CHANNELS[t[1]].get("mc_tz"):
            c += timedelta(hours=6); f += timedelta(hours=6)
        return (f - c).total_seconds() / 3600, c, f
    frt_w0, res_w0, valid_w0 = [], [], 0
    for t in tk:
        if t[7] or t[8]:
            continue
        wk = tk_week(t[3], t[1])
        if wk != "W0":
            continue
        valid_w0 += 1
        fv, c, f = tk_frt(t)
        if f >= c:
            frt_w0.append(fv)
        if t[6] == "已解决" and t[5] and f >= c:
            rr = datetime.strptime(t[5], "%Y-%m-%d %H:%M")
            if CHANNELS[t[1]].get("mc_tz"):
                rr += timedelta(hours=6)
            if rr >= f:
                res_w0.append((rr - f).total_seconds() / 3600)
    assert valid_w0 == TICKET_METRICS["W0"]["valid"], (valid_w0, TICKET_METRICS["W0"]["valid"])
    assert abs(mean(frt_w0) - TICKET_METRICS["W0"]["frt_mean"]) < 0.02
    assert abs(mean(res_w0) - TICKET_METRICS["W0"]["res_mean"]) < 0.02

    # NPS：W0 周内去重
    nps = list(w2["NPS明细"].iter_rows(min_row=2, values_only=True))
    assert len(nps) == len(NPS_RESP)
    w0_rows = [r for r in nps if "2026-01-28" <= r[1][:10] <= "2026-02-03"]
    seen = set()
    vv = []
    for r in sorted(w0_rows, key=lambda x: (x[1], x[0])):
        if r[3] not in seen:
            seen.add(r[3]); vv.append(r[4])
    assert len(vv) == NPS_METRICS["W0"]["valid"]
    p_ = sum(1 for s in vv if s >= 9); d_ = sum(1 for s in vv if s <= 6)
    assert round((p_ - d_) / len(vv) * 100) == NPS_METRICS["W0"]["nps"]

    # CSAT：W0 工单结案回访 去重
    cs = list(w3["CSAT明细"].iter_rows(min_row=2, values_only=True))
    assert len(cs) == len(CSAT_REC)
    w0c = [r for r in cs if r[2] == "工单结案回访" and "2026-01-28" <= r[1][:10] <= "2026-02-03"]
    latest = {}
    for r in w0c:
        key = r[4]
        if key not in latest or (r[1], r[0]) > (latest[key][1], latest[key][0]):
            latest[key] = r
    vals = [r[5] for r in latest.values()]
    assert len(vals) == CSAT_METRICS["W0"]["工单结案回访"]["valid"]
    assert abs(mean(vals) - CSAT_METRICS["W0"]["工单结案回访"]["mean"]) < 0.001

    # 订单：W0 准时妥投率/异常率
    od = list(w4["订单履约明细"].iter_rows(min_row=2, values_only=True))
    assert len(od) == len(ORDERS)
    w0o = [o for o in od if "2026-01-28" <= o[1] <= "2026-02-03"]
    dl = [o for o in w0o if o[9] == "已妥投"]
    ot = sum(1 for o in dl if o[11] == "是")
    ex = sum(1 for o in dl if o[12] == "是")
    assert len(w0o) == ORDER_METRICS["W0"]["total"]
    assert len(dl) == ORDER_METRICS["W0"]["delivered"]
    assert round(ot / len(dl) * 100, 1) == ORDER_METRICS["W0"]["ontime_rate"]
    assert round(ex / len(dl) * 100, 1) == ORDER_METRICS["W0"]["exc_rate"]

    # 退货：W0 退货率/退款CNY
    rt = list(w4["退货退款明细"].iter_rows(min_row=2, values_only=True))
    assert len(rt) == len(RETURNS)
    w0r = [x for x in rt if "2026-01-28" <= x[2] <= "2026-02-03"]
    rr_ = [x for x in w0r if x[3] == "退货退款" and x[4] != "已拒绝"]
    rr_.sort(key=lambda x: (x[1], x[2], x[0]))
    seen_ = set(); nv = 0
    for x in rr_:
        if x[1] not in seen_:
            seen_.add(x[1]); nv += 1
    assert nv == RETURN_METRICS["W0"]["retail_valid"]
    assert round(nv / ORDER_METRICS["W0"]["total"] * 100, 1) == RETURN_METRICS["W0"]["return_rate"]
    # 退款金额
    mr_ = [x for x in w0r if x[3] in ("退货退款", "仅退款") and x[4] == "已完成"]
    mr_.sort(key=lambda x: (x[1], x[2], x[0]))
    seenm_ = set(); cny = 0.0
    for x in mr_:
        if x[1] in seenm_:
            continue
        seenm_.add(x[1])
        cny += float(x[8]) * FX_OF_CCY[x[9]]
    assert abs(cny - RETURN_METRICS["W0"]["refund_cny"]) < 1.0, (cny, RETURN_METRICS["W0"]["refund_cny"])


FX_OF_CCY = {"USD": 7.10, "EUR": 7.80, "JPY": 0.048, "MXN": 0.41, "CNY": 1.0}
verify_from_disk()

# ============ 13. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "entity": "棉朵科技有限公司",
        "event": "2026年货节专项周度监控",
        "weeks": [{"key": w["key"], "label": w["label"], "start": w["start"], "end": w["end"]} for w in WEEKS],
        "channels": CH_LIST,
        "fx": {"USD": 7.10, "EUR": 7.80, "JPY": 0.048, "MXN": 0.41, "CNY": 1.0},
    },
    "counts": {
        "tickets_raw": len(TICKETS),
        "nps_raw": len(NPS_RESP),
        "csat_raw": len(CSAT_REC),
        "orders": len(ORDERS),
        "returns_raw": len(RETURNS),
    },
    "tickets": TICKET_METRICS,
    "nps": NPS_METRICS,
    "csat": CSAT_METRICS,
    "orders": ORDER_METRICS,
    "returns": RETURN_METRICS,
    "alerts": ALERTS,
    "attribution": {
        "cat_delta": CAT_DELTA,
        "ch_delta": CH_DELTA,
        "reason_delta": REASON_DELTA,
        "cat_ontime": CAT_ONTIME,
        "nps_ch_delta": NPS_CH_DELTA,
    },
}
stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# ============ 14. 打印摘要 ============
print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
for k in ["W-1", "W0", "W+1"]:
    t, n, c, o, rr = TICKET_METRICS[k], NPS_METRICS[k], CSAT_METRICS[k], ORDER_METRICS[k], RETURN_METRICS[k]
    print(f"[{k}] tickets valid={t['valid']} FRT={t['frt_mean']}h sla={t['sla_rate']}% res={t['res_mean']}h "
          f"NPS={n['nps']} CSAT={c['工单结案回访']['mean']}/{c['妥投回访']['mean']} "
          f"ontime={o['ontime_rate']}% exc={o['exc_rate']}% ret={rr['return_rate']}% "
          f"refund={rr['refund_cny']:,.0f}CNY")
print("Alerts W0 breaches:", [(a["name"], a["values"]["W0"], a["threshold"]) for a in ALERTS if a["w0_breach"]])
