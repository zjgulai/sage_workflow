#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488290991926 内容选题与排期工作流 > 分析目标受众内容偏好（P1，meta_hit=true）
场景：棉朵BloomBaby 亲子主力妈妈（25-35岁一二线城市）单一主力人群内容品类偏好量化。
差异化（对 T7 跨渠道分群差异）：本题聚焦"单一主力人群"的品类偏好量化——
历史内容表现数据清洗（剔除投流/低质/测试/低曝光）+ 完播率/收藏率/评论率/分享率加权偏好指数
+ delta方法95%置信区间显著性判定 + 品类偏好排序 + 选题池匹配推荐 + 分析口径复核。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成的明细重算写入 stats.json，不硬编码。
"""
import json
import math
import os
import random
import sys
from collections import Counter, defaultdict
from datetime import date, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037488290991926"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
W0 = date(2025, 9, 1)
W1 = date(2025, 11, 30)
SEED = 20250901
MIN_IMP = 5000          # CD-005 低曝光剔除阈值
MIN_N = 5               # PA-005 组合样本数下限（有效内容条数）
HI, LO = 1.15, 0.85     # PA-005 偏好指数强度阈值
Z95 = 1.96

AUDIENCE = "亲子主力妈妈（25-35岁，一二线城市）"

# ============ 月龄子段（单一主力人群内部的宝宝月龄分层） ============
SEGS = ["孕晚期", "新生儿0-6月", "婴儿6-12月", "幼儿1-3岁"]
SEG_KEY = {"孕晚期": "preg", "新生儿0-6月": "nb", "婴儿6-12月": "inf", "幼儿1-3岁": "tod"}

# ============ 内容品类（5类） ============
CATS = ["科普", "测评", "育儿攻略", "生活方式", "直播切片"]

# ============ 渠道（4个，国内四渠道矩阵） ============
# code -> (名称, 日更基线, 单帖曝光基数, 可用品类, 品类权重)
CH = {
    "XHS": {"name": "小红书", "daily": 3.0, "imp": 38000,
            "cats": ["科普", "测评", "育儿攻略", "生活方式"],
            "cat_w": {"科普": .24, "测评": .27, "育儿攻略": .23, "生活方式": .26}},
    "DY":  {"name": "抖音", "daily": 2.8, "imp": 58000,
            "cats": CATS,
            "cat_w": {"科普": .19, "测评": .20, "育儿攻略": .20, "生活方式": .23, "直播切片": .18}},
    "SPH": {"name": "视频号", "daily": 1.5, "imp": 26000,
            "cats": CATS,
            "cat_w": {"科普": .20, "测评": .18, "育儿攻略": .20, "生活方式": .18, "直播切片": .24}},
    "GZH": {"name": "公众号", "daily": 1.0, "imp": 14000,
            "cats": ["科普", "测评", "育儿攻略", "生活方式"],
            "cat_w": {"科普": .30, "测评": .22, "育儿攻略": .30, "生活方式": .18}},
}
CH_NAME = {k: v["name"] for k, v in CH.items()}

# ============ 品类基准互动率画像 (完播率, 收藏率, 评论率, 分享率) ============
BASE_RATE = {
    "科普":    (0.28, 0.048, 0.010, 0.009),
    "测评":    (0.33, 0.046, 0.019, 0.010),
    "育儿攻略": (0.27, 0.052, 0.014, 0.013),
    "生活方式": (0.27, 0.038, 0.016, 0.018),
    "直播切片": (0.44, 0.020, 0.024, 0.019),
}
BASE_LIKE = {"科普": 0.045, "测评": 0.060, "育儿攻略": 0.055, "生活方式": 0.048, "直播切片": 0.058}
# 品类归因订单率基准（/曝光）
ORDER_BASE = {"科普": 0.0012, "测评": 0.0020, "育儿攻略": 0.0016,
              "生活方式": 0.0014, "直播切片": 0.0018}

# ============ 品类×月龄子段互动偏好乘数（真实偏好，驱动生成数据） ============
CAT_SEG_PREF = {
    "科普":    {"preg": 1.35, "nb": 1.15, "inf": 1.10, "tod": 0.90},
    "测评":    {"preg": 1.35, "nb": 1.24, "inf": 1.08, "tod": 0.95},
    "育儿攻略": {"preg": 1.20, "nb": 1.15, "inf": 1.35, "tod": 1.25},
    "生活方式": {"preg": 0.85, "nb": 0.95, "inf": 1.10, "tod": 1.55},
    "直播切片": {"preg": 0.70, "nb": 1.40, "inf": 1.30, "tod": 1.00},
}
# 品类×月龄子段转化偏好乘数（与互动偏好部分背离）
CAT_SEG_ORDER_PREF = {
    "科普":    {"preg": 1.20, "nb": 1.05, "inf": 1.00, "tod": 0.90},
    "测评":    {"preg": 1.30, "nb": 1.15, "inf": 1.00, "tod": 0.85},
    "育儿攻略": {"preg": 1.10, "nb": 1.20, "inf": 1.25, "tod": 1.15},
    "生活方式": {"preg": 0.80, "nb": 0.90, "inf": 1.05, "tod": 1.30},
    "直播切片": {"preg": 0.70, "nb": 1.35, "inf": 1.25, "tod": 1.00},
}
# 品类→月龄子段条件分布（内容投放结构，非偏好）
SEG_CAT_W = {
    "科普":    {"preg": .20, "nb": .30, "inf": .32, "tod": .18},
    "测评":    {"preg": .30, "nb": .28, "inf": .27, "tod": .15},
    "育儿攻略": {"preg": .15, "nb": .32, "inf": .33, "tod": .20},
    "生活方式": {"preg": .08, "nb": .25, "inf": .32, "tod": .35},
    "直播切片": {"preg": .03, "nb": .35, "inf": .38, "tod": .24},
}
# 渠道×品类互动乘数
CH_CAT_PREF = {
    "XHS": {"科普": 1.00, "测评": 1.10, "育儿攻略": 1.05, "生活方式": 1.15},
    "DY":  {"科普": 0.95, "测评": 1.05, "育儿攻略": 1.00, "生活方式": 1.00, "直播切片": 1.20},
    "SPH": {"科普": 0.95, "测评": 0.95, "育儿攻略": 1.00, "生活方式": 1.00, "直播切片": 1.15},
    "GZH": {"科普": 1.10, "测评": 0.95, "育儿攻略": 1.10, "生活方式": 0.95},
}

# ============ 主题（20个，归属品类，带月龄亲和与SKU池） ============
# segs: 主题对月龄子段的内容适配权重；sku_pool: 关联SKU；order_k: 主题级转化微调
TOPICS = [
    # 科普 4
    {"name": "纸尿裤成分与安全标准科普", "cat": "科普", "order_k": 1.05,
     "segs": {"preg": .30, "nb": .35, "inf": .25, "tod": .10}, "sku_pool": ["SK-NB301", "SK-NB302"]},
    {"name": "辅食添加第一口怎么选科普", "cat": "科普", "order_k": 1.00,
     "segs": {"preg": .15, "nb": .20, "inf": .40, "tod": .25}, "sku_pool": ["SK-FD301", "SK-FD302"]},
    {"name": "婴儿洗护成分安全科普", "cat": "科普", "order_k": 0.95,
     "segs": {"preg": .25, "nb": .35, "inf": .30, "tod": .10}, "sku_pool": ["SK-WH301", "SK-WH302"]},
    {"name": "奶粉段数与冲泡水温科普", "cat": "科普", "order_k": 1.10,
     "segs": {"preg": .40, "nb": .35, "inf": .20, "tod": .05}, "sku_pool": ["SK-MLK301", "SK-MLK302"]},
    # 测评 4
    {"name": "纸尿裤实测对比渗漏与柔软度", "cat": "测评", "order_k": 1.15,
     "segs": {"preg": .35, "nb": .35, "inf": .25, "tod": .05}, "sku_pool": ["SK-NB301", "SK-NB303"]},
    {"name": "婴儿奶粉冲泡溶解度实测", "cat": "测评", "order_k": 1.20,
     "segs": {"preg": .40, "nb": .30, "inf": .25, "tod": .05}, "sku_pool": ["SK-MLK301", "SK-MLK303"]},
    {"name": "婴儿推车避震与收纳实测", "cat": "测评", "order_k": 0.90,
     "segs": {"preg": .40, "nb": .35, "inf": .20, "tod": .05}, "sku_pool": ["SK-TR301", "SK-TR302"]},
    {"name": "婴儿洗护套装温和度实测", "cat": "测评", "order_k": 0.95,
     "segs": {"preg": .25, "nb": .30, "inf": .35, "tod": .10}, "sku_pool": ["SK-WH301", "SK-WH303"]},
    # 育儿攻略 4
    {"name": "新生儿睡眠训练分阶段攻略", "cat": "育儿攻略", "order_k": 0.90,
     "segs": {"preg": .20, "nb": .45, "inf": .30, "tod": .05}, "sku_pool": ["SK-NB304", "SK-WH303"]},
    {"name": "辅食添加步骤与过敏观察攻略", "cat": "育儿攻略", "order_k": 1.15,
     "segs": {"preg": .15, "nb": .15, "inf": .40, "tod": .30}, "sku_pool": ["SK-FD301", "SK-FD303", "SK-FD304"]},
    {"name": "如厕训练分阶段攻略", "cat": "育儿攻略", "order_k": 1.00,
     "segs": {"preg": .05, "nb": .15, "inf": .35, "tod": .45}, "sku_pool": ["SK-NB305", "SK-FD304"]},
    {"name": "分离焦虑安抚与陪伴攻略", "cat": "育儿攻略", "order_k": 0.95,
     "segs": {"preg": .05, "nb": .20, "inf": .35, "tod": .40}, "sku_pool": ["SK-TY301", "SK-TY302"]},
    # 生活方式 4
    {"name": "亲子周末一日游路线分享", "cat": "生活方式", "order_k": 1.10,
     "segs": {"preg": .10, "nb": .25, "inf": .30, "tod": .35}, "sku_pool": ["SK-TR301", "SK-TY303"]},
    {"name": "宝妈收纳好物与动线整理", "cat": "生活方式", "order_k": 0.85,
     "segs": {"preg": .15, "nb": .30, "inf": .35, "tod": .20}, "sku_pool": ["SK-WH302", "SK-TY302"]},
    {"name": "亲子手工DIY周末玩法", "cat": "生活方式", "order_k": 0.90,
     "segs": {"preg": .05, "nb": .20, "inf": .35, "tod": .40}, "sku_pool": ["SK-TY301", "SK-TY303"]},
    {"name": "宝宝辅食家常食谱合集", "cat": "生活方式", "order_k": 1.20,
     "segs": {"preg": .10, "nb": .15, "inf": .40, "tod": .35}, "sku_pool": ["SK-FD302", "SK-FD303"]},
    # 直播切片 4
    {"name": "双11大促直播精华回放", "cat": "直播切片", "order_k": 1.25,
     "segs": {"preg": .05, "nb": .30, "inf": .40, "tod": .25}, "sku_pool": ["SK-MLK302", "SK-NB302"]},
    {"name": "新品纸尿裤首发直播切片", "cat": "直播切片", "order_k": 1.15,
     "segs": {"preg": .10, "nb": .35, "inf": .40, "tod": .15}, "sku_pool": ["SK-NB301", "SK-NB303"]},
    {"name": "会员日洗护专场答疑切片", "cat": "直播切片", "order_k": 0.95,
     "segs": {"preg": .10, "nb": .30, "inf": .35, "tod": .25}, "sku_pool": ["SK-WH301", "SK-WH303"]},
    {"name": "冬季玩具直播福利切片", "cat": "直播切片", "order_k": 1.05,
     "segs": {"preg": .05, "nb": .25, "inf": .35, "tod": .35}, "sku_pool": ["SK-TY301", "SK-TY302"]},
]
TOPIC_BY_CAT = defaultdict(list)
for t in TOPICS:
    TOPIC_BY_CAT[t["cat"]].append(t)
TOPIC2CAT = {t["name"]: t["cat"] for t in TOPICS}

# SKU → (类目, 价格带)
SKU = {
    "SK-NB301": ("纸尿裤", (89, 199)), "SK-NB302": ("纸尿裤", (169, 329)), "SK-NB303": ("纸尿裤", (129, 259)),
    "SK-NB304": ("纸尿裤", (99, 219)), "SK-NB305": ("纸尿裤", (59, 139)),
    "SK-MLK301": ("奶粉", (199, 399)), "SK-MLK302": ("奶粉", (299, 599)), "SK-MLK303": ("奶粉", (259, 499)),
    "SK-FD301": ("辅食", (39, 79)), "SK-FD302": ("辅食", (59, 129)), "SK-FD303": ("辅食", (45, 99)),
    "SK-FD304": ("辅食", (69, 139)),
    "SK-WH301": ("洗护", (59, 129)), "SK-WH302": ("洗护", (89, 199)), "SK-WH303": ("洗护", (49, 109)),
    "SK-TY301": ("玩具", (49, 199)), "SK-TY302": ("玩具", (99, 399)), "SK-TY303": ("玩具", (39, 159)),
    "SK-TR301": ("出行装备", (299, 899)), "SK-TR302": ("出行装备", (129, 499)),
}

# 偏好指数权重：完播/收藏/评论/分享（合计1.0）
W_METRIC = {"comp": 0.40, "fav": 0.30, "com": 0.20, "sha": 0.10}
METRICS = ["comp", "fav", "com", "sha"]

rng = random.Random(SEED)


def wc(pairs):
    tot = sum(w for _, w in pairs)
    x = rng.random() * tot
    for v, w in pairs:
        x -= w
        if x <= 0:
            return v
    return pairs[-1][0]


def lognorm_h(mean, sigma=0.5):
    mu = math.log(mean) - sigma * sigma / 2
    return max(0.05, rng.lognormvariate(mu, sigma))


def daterange(d0, d1):
    d = d0
    while d <= d1:
        yield d
        d += timedelta(days=1)


def sku_aov(sku):
    cat, (lo, hi) = SKU[sku]
    return rng.randrange(lo, hi + 1, 10)


def write_table(wb, sheet_name, title, headers, rows, widths, notes=None):
    if len(wb.worksheets) == 1 and wb.active.title == "Sheet" and wb.active.max_row == 1:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for r, row in enumerate(rows, 4):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = "A4"
    if notes:
        ws.cell(row=len(rows) + 5, column=1, value="注：" + notes)
    return ws


def save_wb(wb, path):
    wb.save(path)


# ============================================================
# 1. 生成历史内容表现数据
# ============================================================
records = []


def sample_topic(cat, seg):
    cands = TOPIC_BY_CAT[cat]
    ws = [max(t["segs"].get(seg, 0.02), 0.02) for t in cands]
    return wc(list(zip(cands, ws)))


def make_record(ch_code, day, cat=None, seg=None, topic=None, flag="正常",
                imp_override=None, metric_boost=1.0):
    ch = CH[ch_code]
    if cat is None:
        cat = wc([(c, ch["cat_w"][c]) for c in ch["cats"]])
    if seg is None:
        seg = wc([(s, SEG_CAT_W[cat][SEG_KEY[s]]) for s in SEGS])
    if topic is None:
        topic = sample_topic(cat, seg)
    comp_b, fav_b, com_b, sha_b = BASE_RATE[cat]
    seg_k = CAT_SEG_PREF[cat][SEG_KEY[seg]]
    ch_k = CH_CAT_PREF[ch_code][cat]
    topic_k = rng.uniform(0.92, 1.08)
    # 曝光：渠道基数 × 品类系数 × 日波动
    cat_imp_k = {"科普": 0.92, "测评": 0.85, "育儿攻略": 0.88, "生活方式": 1.00, "直播切片": 1.12}[cat]
    imp = int(ch["imp"] * cat_imp_k * lognorm_h(1.0, 0.42) * rng.uniform(0.55, 1.45))
    imp = max(300, imp)
    if imp_override is not None:
        imp = imp_override
    boost = metric_boost
    comp_n = int(imp * comp_b * seg_k * ch_k * topic_k * boost * rng.uniform(0.85, 1.15))
    fav_n = int(imp * fav_b * seg_k * ch_k * topic_k * boost * rng.uniform(0.80, 1.20))
    com_n = int(imp * com_b * seg_k * ch_k * topic_k * boost * rng.uniform(0.75, 1.25))
    sha_n = int(imp * sha_b * seg_k * ch_k * topic_k * boost * rng.uniform(0.75, 1.25))
    like_n = int(imp * BASE_LIKE[cat] * seg_k * ch_k * rng.uniform(0.8, 1.2))
    # 归因订单与GMV（转化偏好独立乘数）
    ord_k = CAT_SEG_ORDER_PREF[cat][SEG_KEY[seg]] * topic["order_k"]
    order_n = int(imp * ORDER_BASE[cat] * ord_k * rng.uniform(0.75, 1.30))
    sku = rng.choice(topic["sku_pool"])
    gmv = round(order_n * sku_aov(sku) * rng.uniform(0.9, 1.35), 2)
    records.append({
        "id": "", "ch": ch_code, "cat": cat, "topic": topic["name"], "seg": seg,
        "sku": sku, "day": day.isoformat(), "imp": imp,
        "comp": comp_n, "fav": fav_n, "com": com_n, "sha": sha_n, "like": like_n,
        "order": order_n, "gmv": gmv, "flag": flag,
    })
    return records[-1]


# --- 正常候选：按渠道日更基线生成 ---
for day in daterange(W0, W1):
    for ch_code, ch in CH.items():
        rate = ch["daily"]
        n = int(rate) + (1 if rng.random() < (rate - int(rate)) * rng.uniform(0.7, 1.3) else 0)
        for _ in range(max(0, n)):
            make_record(ch_code, day)

# --- 低曝光记录（CD-005）：从正常记录中抽取改写曝光与互动 ---
normal_idx = [i for i, r in enumerate(records) if r["flag"] == "正常"]
lowimp_idx = set(rng.sample(normal_idx, 52))
for i in lowimp_idx:
    r = records[i]
    new_imp = rng.randrange(800, 4800)
    scale = new_imp / max(r["imp"], 1)
    r["imp"] = new_imp
    for m in ("comp", "fav", "com", "sha", "like", "order"):
        r[m] = max(0, int(r[m] * scale * rng.uniform(0.8, 1.2)))
    r["gmv"] = round(r["gmv"] * scale * rng.uniform(0.8, 1.2), 2)

# --- 投流记录（CD-002）：流量与互动虚高 ---
for _ in range(30):
    ch_code = rng.choice(list(CH.keys()))
    make_record(ch_code, W0 + timedelta(days=rng.randrange((W1 - W0).days + 1)),
                flag="投流", metric_boost=rng.uniform(1.45, 1.95))

# --- 低质记录（CD-003）：搬运/洗稿/水军稿，互动率异常低 ---
for _ in range(22):
    ch_code = rng.choice(list(CH.keys()))
    make_record(ch_code, W0 + timedelta(days=rng.randrange((W1 - W0).days + 1)),
                flag="低质", metric_boost=rng.uniform(0.30, 0.55))

# --- 测试记录（CD-004） ---
for _ in range(4):
    ch_code = rng.choice(list(CH.keys()))
    make_record(ch_code, W0 + timedelta(days=rng.randrange((W1 - W0).days + 1)),
                flag="测试")

# 分配内容ID
for i, r in enumerate(records, 1):
    r["id"] = f"CT{i:05d}"

N_RAW = len(records)

# ============================================================
# 2. 数据清洗（CD-001~006）
# ============================================================
def clean_reason(r):
    """返回剔除原因；None=有效。优先级：测试>投流>低质>低曝光。"""
    if r["flag"] == "测试":
        return "测试"
    if r["flag"] == "投流":
        return "投流"
    if r["flag"] == "低质":
        return "低质"
    if r["imp"] < MIN_IMP:
        return "低曝光"
    return None


excl = Counter()
valid = []
for r in records:
    reason = clean_reason(r)
    if reason is None:
        valid.append(r)
    else:
        excl[reason] += 1
N_VALID = len(valid)
N_EXCL = N_RAW - N_VALID

# ============================================================
# 3. 分析引擎：指标/偏好指数/置信区间/判定
# ============================================================
def cell_stats(rows):
    """rows: 有效记录列表。返回聚合指标与PI统计。"""
    n = len(rows)
    if n == 0:
        return None
    N = sum(r["imp"] for r in rows)
    rates = {}
    for m in METRICS:
        rates[m] = sum(r[m] for r in rows) / N
    return {"n": n, "imp": N, "rates": rates,
            "like_rate": sum(r["like"] for r in rows) / N,
            "order_rate": sum(r["order"] for r in rows) / N,
            "orders": sum(r["order"] for r in rows),
            "gmv": sum(r["gmv"] for r in rows)}


# 全有效样本基准
BASE_CELL = cell_stats(valid)
BASE_RATES = BASE_CELL["rates"]


def pi_stats(cell):
    """对 cell_stats 结果计算偏好指数、95%CI、显著性、强度判定。"""
    n, N = cell["n"], cell["imp"]
    rates = cell["rates"]
    sub = {m: rates[m] / BASE_RATES[m] for m in METRICS}
    pi = sum(W_METRIC[m] * sub[m] for m in METRICS)
    # delta方法：Var(PI)≈Σ (w_i/r_i)^2 * Var(r_gi)，Var(r_gi)≈r_gi(1-r_gi)/N（binomial近似）
    var = 0.0
    for m in METRICS:
        r_i = BASE_RATES[m]
        r_g = rates[m]
        var += (W_METRIC[m] / r_i) ** 2 * (r_g * (1 - r_g) / N if N > 0 else 0.0)
    se = math.sqrt(var)
    lo, hi = pi - Z95 * se, pi + Z95 * se
    if lo > 1.0:
        sig = "显著偏高"
    elif hi < 1.0:
        sig = "显著偏低"
    else:
        sig = "不显著"
    if n < MIN_N:
        strength = "样本不足"
        sig = "—"
    else:
        if pi >= HI:
            strength = "偏好高"
        elif pi <= LO:
            strength = "偏好低"
        else:
            strength = "中性"
    return {"pi": pi, "se": se, "ci_lo": lo, "ci_hi": hi, "sig": sig, "strength": strength}


def full_cell(rows):
    c = cell_stats(rows)
    if c is None:
        return None
    c.update(pi_stats(c))
    c["o1000"] = c["orders"] / c["imp"] * 1000
    c["gmv1000"] = c["gmv"] / c["imp"] * 1000
    return c


# --- 分组 ---
by_cat = defaultdict(list)
by_cat_seg = defaultdict(list)
by_ch_cat = defaultdict(list)
for r in valid:
    by_cat[r["cat"]].append(r)
    by_cat_seg[(r["seg"], r["cat"])].append(r)
    by_ch_cat[(r["ch"], r["cat"])].append(r)

CAT_RESULT = {cat: full_cell(rows) for cat, rows in by_cat.items()}
CELL_RESULT = {(seg, cat): full_cell(rows) for (seg, cat), rows in by_cat_seg.items()}
CHCAT_RESULT = {(ch, cat): full_cell(rows) for (ch, cat), rows in by_ch_cat.items()}

# 品类总榜排名（按PI降序；样本不足不参与——本数据品类均n≥5）
cat_rank = sorted([c for c in CAT_RESULT.values() if c["n"] >= MIN_N],
                  key=lambda x: -x["pi"])
for rank, c in enumerate(cat_rank, 1):
    c["rank"] = rank

# ============================================================
# 4. 选题池匹配推荐（PA-006）
# ============================================================
def build_topic_pool():
    """2026年1月候选选题池：按月龄子段分配，品类覆盖各子段偏好结构。"""
    pool = []
    # (编号, 选题方向, 品类, 月龄子段, SKU, 成本元, 建议渠道)
    specs = [
        # 孕晚期：测评/科普/育儿攻略为主
        ("T202601", "孕晚期待产包清单：纸尿裤/奶粉/洗护一次备齐", "育儿攻略", "孕晚期", "SK-NB302", 3200, "小红书"),
        ("T202602", "三款纸尿裤渗漏实测对比，孕晚期提前看", "测评", "孕晚期", "SK-NB301", 4500, "抖音"),
        ("T202603", "奶粉段数与冲泡水温一页讲清", "科普", "孕晚期", "SK-MLK301", 1800, "公众号"),
        ("T202604", "婴儿推车避震与收纳实测，孕晚期选购参考", "测评", "孕晚期", "SK-TR301", 5200, "视频号"),
        ("T202605", "新生儿睡眠训练分阶段攻略（孕晚期预习版）", "育儿攻略", "孕晚期", "SK-WH303", 2600, "小红书"),
        ("T202606", "纸尿裤成分与安全标准科普", "科普", "孕晚期", "SK-NB301", 1500, "公众号"),
        ("T202607", "待产入院清单与月子用品选购指南", "育儿攻略", "孕晚期", "SK-FD301", 2200, "小红书"),
        ("T202608", "年货节奶粉组合装测评", "测评", "孕晚期", "SK-MLK302", 4800, "抖音"),
        ("T202609", "亲子周末一日游路线（孕晚期轻量版）", "生活方式", "孕晚期", "SK-TR302", 2000, "小红书"),
        # 新生儿0-6月：直播切片/测评/科普
        ("T202610", "新生儿夜醒应对直播切片：答疑+福利", "直播切片", "新生儿0-6月", "SK-WH301", 3800, "视频号"),
        ("T202611", "纸尿裤实测对比：夜用vs日用渗漏", "测评", "新生儿0-6月", "SK-NB303", 4200, "抖音"),
        ("T202612", "新生儿睡眠训练分阶段攻略", "育儿攻略", "新生儿0-6月", "SK-NB304", 2800, "小红书"),
        ("T202613", "婴儿洗护成分安全科普", "科普", "新生儿0-6月", "SK-WH302", 1600, "公众号"),
        ("T202614", "双11直播精华：奶粉囤货攻略回放", "直播切片", "新生儿0-6月", "SK-MLK302", 3500, "抖音"),
        ("T202615", "婴儿奶粉冲泡溶解度实测", "测评", "新生儿0-6月", "SK-MLK303", 4600, "视频号"),
        ("T202616", "红屁股护理与护臀成分科普", "科普", "新生儿0-6月", "SK-WH301", 1700, "小红书"),
        ("T202617", "年货节纸尿裤组合装直播切片", "直播切片", "新生儿0-6月", "SK-NB302", 4000, "视频号"),
        ("T202618", "新生儿必备清单：0-6月用品一次看齐", "育儿攻略", "新生儿0-6月", "SK-NB305", 2400, "小红书"),
        ("T202619", "宝妈收纳好物：奶粉罐/辅食盒收纳动线", "生活方式", "新生儿0-6月", "SK-WH302", 1900, "小红书"),
        # 婴儿6-12月：育儿攻略/直播切片/科普
        ("T202620", "辅食添加步骤与过敏观察攻略", "育儿攻略", "婴儿6-12月", "SK-FD301", 3000, "小红书"),
        ("T202621", "双11直播精华：辅食机+辅食组合", "直播切片", "婴儿6-12月", "SK-FD302", 3600, "抖音"),
        ("T202622", "辅食添加第一口怎么选科普", "科普", "婴儿6-12月", "SK-FD303", 1500, "公众号"),
        ("T202623", "如厕训练分阶段攻略（启蒙期）", "育儿攻略", "婴儿6-12月", "SK-NB305", 2600, "小红书"),
        ("T202624", "婴儿洗护套装温和度实测", "测评", "婴儿6-12月", "SK-WH303", 4400, "视频号"),
        ("T202625", "年货节直播答疑切片：辅食/洗护专场", "直播切片", "婴儿6-12月", "SK-FD304", 3700, "视频号"),
        ("T202626", "宝宝辅食家常食谱合集（10款）", "生活方式", "婴儿6-12月", "SK-FD302", 2100, "小红书"),
        ("T202627", "奶粉段数与冲泡水温科普（进阶）", "科普", "婴儿6-12月", "SK-MLK301", 1600, "公众号"),
        ("T202628", "婴儿推车避震与收纳实测（进阶）", "测评", "婴儿6-12月", "SK-TR302", 5000, "抖音"),
        ("T202629", "分离焦虑安抚与陪伴攻略", "育儿攻略", "婴儿6-12月", "SK-TY301", 2700, "小红书"),
        # 幼儿1-3岁：生活方式/育儿攻略/测评
        ("T202630", "亲子手工DIY周末玩法合集", "生活方式", "幼儿1-3岁", "SK-TY303", 2300, "小红书"),
        ("T202631", "如厕训练分阶段攻略（幼儿进阶）", "育儿攻略", "幼儿1-3岁", "SK-FD304", 2500, "小红书"),
        ("T202632", "分离焦虑安抚与陪伴攻略（幼儿版）", "育儿攻略", "幼儿1-3岁", "SK-TY302", 2600, "视频号"),
        ("T202633", "亲子周末一日游路线分享（幼儿版）", "生活方式", "幼儿1-3岁", "SK-TR301", 2200, "小红书"),
        ("T202634", "宝宝辅食家常食谱合集（幼儿加餐）", "生活方式", "幼儿1-3岁", "SK-FD303", 2000, "公众号"),
        ("T202635", "冬季玩具直播福利切片", "直播切片", "幼儿1-3岁", "SK-TY301", 3900, "抖音"),
        ("T202636", "婴儿洗护套装温和度实测（幼儿续用）", "测评", "幼儿1-3岁", "SK-WH302", 4300, "视频号"),
        ("T202637", "纸尿裤成分与安全标准科普（幼儿夜用）", "科普", "幼儿1-3岁", "SK-NB304", 1400, "公众号"),
        ("T202638", "年货节亲子好物直播切片", "直播切片", "幼儿1-3岁", "SK-TY302", 4100, "视频号"),
        ("T202639", "亲子收纳好物：玩具/绘本收纳动线", "生活方式", "幼儿1-3岁", "SK-TY303", 1800, "小红书"),
    ]
    for cid, title, cat, seg, sku, cost, ch_name in specs:
        pool.append({"id": cid, "title": title, "cat": cat, "seg": seg,
                     "sku": sku, "cost": cost, "ch": ch_name})
    return pool


TOPIC_POOL = build_topic_pool()

# 推荐：每个月龄子段 → 品类×子段矩阵 Top2 品类（n≥5按PI降序）→ 选题池品类命中按成本升序Top5
RECS = {}
for seg in SEGS:
    cells = [(cat, CELL_RESULT[(seg, cat)]) for cat in CATS if (seg, cat) in CELL_RESULT]
    elig = [(cat, c) for cat, c in cells if c["n"] >= MIN_N and c["strength"] != "样本不足"]
    elig.sort(key=lambda x: -x[1]["pi"])
    top_cats = [cat for cat, _ in elig[:2]]
    pool_seg = [t for t in TOPIC_POOL if t["seg"] == seg]
    matched = [t for t in pool_seg if t["cat"] in top_cats]
    matched.sort(key=lambda x: x["cost"])
    RECS[seg] = {"top_cats": top_cats,
                 "top_pi": {cat: round(CELL_RESULT[(seg, cat)]["pi"], 3) for cat in top_cats},
                 "pool_n": len(pool_seg), "matched_n": len(matched),
                 "rec": matched[:5]}

# ============================================================
# 5. 写附件
# ============================================================
wb = openpyxl.Workbook()
rows = [[r["id"], CH_NAME[r["ch"]], r["ch"], r["cat"], r["topic"], r["seg"],
         r["sku"], r["day"], r["imp"], r["comp"], r["like"], r["fav"], r["com"], r["sha"],
         r["order"], r["gmv"], r["flag"]] for r in records]
write_table(wb, "内容表现", f"{BRAND}历史内容表现数据（2025-09-01~11-30，{AUDIENCE}）",
            ["内容ID", "渠道", "渠道code", "内容品类", "主题", "目标月龄段", "关联SKU",
             "发布日期", "曝光", "完播数", "点赞数", "收藏数", "评论数", "分享数",
             "归因订单数", "GMV(元)", "数据标记"],
            rows, [10, 10, 8, 10, 26, 12, 11, 12, 10, 9, 9, 9, 9, 9, 10, 11, 9],
            notes="完播数=视频完播/图文阅读完成，统一口径；GMV为归因订单金额（元）；"
                  "数据标记∈正常/投流/低质/测试；分析前须按附件04 CD-001~006清洗。")
save_wb(wb, os.path.join(ATT, "附件01_历史内容表现数据.xlsx"))

# ---------- 附件02 受众画像 ----------
wb = openpyxl.Workbook()
# 月龄段×渠道 受众基数（主力人群内部结构）
aud_rows = []
seg_base = {"preg": 62000, "nb": 148000, "inf": 156000, "tod": 118000}
ch_seg_adj = {"XHS": {"preg": 1.15, "nb": 1.05, "inf": 1.0, "tod": 0.95},
              "DY":  {"preg": 0.90, "nb": 1.10, "inf": 1.05, "tod": 1.00},
              "SPH": {"preg": 0.95, "nb": 1.00, "inf": 1.00, "tod": 1.05},
              "GZH": {"preg": 1.20, "nb": 0.95, "inf": 0.95, "tod": 0.90}}
for seg in SEGS:
    for ch_code in ["XHS", "DY", "SPH", "GZH"]:
        fans = int(seg_base[SEG_KEY[seg]] * ch_seg_adj[ch_code][SEG_KEY[seg]] * rng.uniform(0.92, 1.08))
        reach = int(fans * rng.uniform(0.30, 0.45))
        buyers = int(fans * rng.uniform(0.018, 0.035))
        aud_rows.append([seg, CH_NAME[ch_code], fans, reach, buyers])
write_table(wb, "受众画像", f"{BRAND}{AUDIENCE}受众画像（2025-11月度快照）",
            ["宝宝月龄段", "渠道", "粉丝数", "月触达人数", "月成交买家数"], aud_rows,
            [14, 10, 12, 12, 12],
            notes="受众画像为人群规模背景，不作为偏好指数分母；全部记录目标人群均为"
                  f"{AUDIENCE}，月龄段为内容投放目标标签。")
# 人群属性 sheet
attr_rows = [
    ["年龄段", "25-35岁（核心25-32岁）"],
    ["城市层级", "一线城市约52%，新一线/二线约48%"],
    ["身份角色", "妈妈为主（约92%），爸爸/祖辈代约8%"],
    ["宝宝月龄结构", "孕晚期约12%、新生儿0-6月约28%、婴儿6-12月约30%、幼儿1-3岁约30%"],
    ["内容消费时段", "晚20:00-23:00为主，午间12:00-13:30次之"],
    ["决策特征", "决策前重测评/科普，使用期重攻略/切片，学龄前转生活方式"],
]
ws2 = wb.create_sheet("人群属性")
write_title(ws2, f"{BRAND}{AUDIENCE}人群属性画像", 2)
for c, h in enumerate(["属性", "说明"], 1):
    ws2.cell(row=3, column=c, value=h)
style_header(ws2, 3, 2)
for r, row in enumerate(attr_rows, 4):
    ws2.cell(row=r, column=1, value=row[0])
    ws2.cell(row=r, column=2, value=row[1])
autowidth(ws2, [16, 80])
wrap_all(ws2, 3)
ws2.freeze_panes = "A4"
save_wb(wb, os.path.join(ATT, "附件02_受众画像数据.xlsx"))

# ---------- 附件03 候选选题池 ----------
wb = openpyxl.Workbook()
rows = [[t["id"], t["title"], t["cat"], t["seg"], t["sku"], t["cost"], t["ch"]]
        for t in TOPIC_POOL]
write_table(wb, "候选选题池", f"{BRAND}2026年1月候选选题池（{len(TOPIC_POOL)}条，目标人群={AUDIENCE}）",
            ["选题编号", "选题方向", "内容品类", "目标月龄段", "关联SKU", "预估制作成本(元)", "建议渠道"],
            rows, [10, 46, 10, 12, 11, 14, 10],
            notes="内容品类∈科普/测评/育儿攻略/生活方式/直播切片；目标月龄段∈四个人群子段；"
                  "成本为单条制作预估（元）；建议渠道∈小红书/抖音/视频号/公众号。")
save_wb(wb, os.path.join(ATT, "附件03_候选选题池.xlsx"))

# ---------- 附件04 数据清洗规则 ----------
wb = openpyxl.Workbook()
CD_RULES = [
    ["CD-001", "清洗范围", f"分析窗口=2025-09-01~2025-11-30；数据标记≠「正常」的记录按对应规则剔除；有效样本=数据标记为「正常」且曝光≥5000的记录。"],
    ["CD-002", "投流剔除", "数据标记为「投流」的记录整体剔除——付费推广流量的互动不代表自然内容偏好。"],
    ["CD-003", "低质剔除", "数据标记为「低质」的记录整体剔除——搬运/洗稿/水军稿的互动数据异常，不进入偏好分析。"],
    ["CD-004", "测试剔除", "数据标记为「测试」的记录整体剔除——内部测试/预发内容不构成真实受众反馈。"],
    ["CD-005", "低曝光剔除", "数据标记为「正常」但曝光<5000的记录剔除——低质/小样本噪声不参与分群比较。"],
    ["CD-006", "剔除归因优先级", "一条记录命中多条规则时按「测试>投流>低质>低曝光」顺序归因计数；有效=已匹配口径=全部剔除规则均不命中。"],
]
write_table(wb, "清洗规则", "历史内容表现数据清洗规则 CD-001~006", ["规则号", "主题", "规则内容"],
            CD_RULES, [10, 16, 110])
DQ = [
    ["Q1", "投流记录与自然流量混排，互动指标虚高", "按CD-002按数据标记剔除，不参与偏好指数计算"],
    ["Q2", "低质搬运/洗稿内容互动率异常偏低", "按CD-003按数据标记剔除"],
    ["Q3", "部分正常记录曝光<5000，样本量不足", "按CD-005剔除；清单预估低曝光记录约70条，实测数以清洗漏斗为准（待核验）"],
    ["Q4", "视频号直播切片完播数口径为观看时长≥80%（与视频完播口径不同）", "按PA-001统一完播率口径=完播数/曝光，不单独调整"],
    ["Q5", "GMV含跨境订单（美元），与境内订单币种混杂", "GMV统一折算为人民币元后统计；千次播放GMV仅作商业参考不参与偏好判定"],
]
write_table(wb, "数据质量问题", "已知数据质量问题清单 Q1~Q5（待核验）",
            ["编号", "问题描述", "预期处置口径"], DQ, [8, 70, 50])
save_wb(wb, os.path.join(ATT, "附件04_数据清洗规则.xlsx"))

# ---------- 附件05 分析口径与阈值 ----------
wb = openpyxl.Workbook()
PA_RULES = [
    ["PA-001", "指标定义", "完播率=完播数/曝光；收藏率=收藏数/曝光；评论率=评论数/曝光；分享率=分享数/曝光；点赞率=点赞数/曝光（仅参考不入指）；归因订单率=归因订单数/曝光；千次播放订单=归因订单数/曝光×1000；千次播放GMV=GMV(元)/曝光×1000", "分母均为曝光"],
    ["PA-002", "分组维度", "品类偏好总榜（5品类）、品类×月龄子段矩阵（5×4=20格）、品类×渠道基准（渠道×品类组合，样本数≥5）三组矩阵", "3组"],
    ["PA-003", "偏好指数", "PI_g=Σw_i×(r_gi/r_i)，i∈{完播率,收藏率,评论率,分享率}；权重w=(完播0.40,收藏0.30,评论0.20,分享0.10)；r_i为全有效样本加权基准率", "PI基准=1.0"],
    ["PA-004", "显著性判定", "对PI做95%置信区间：CI=PI±1.96×SE；SE²=Σ(w_i/r_i)²×r_gi(1−r_gi)/N_g（delta方法，binomial近似，指标间协方差忽略）；CI下限>1.0判「显著偏高」、上限<1.0判「显著偏低」、否则「不显著」；样本不足格不做显著性判定", "95%CI"],
    ["PA-005", "强度判定与样本门槛", "PI≥1.15偏好高、≤0.85偏好低、其余中性；组合样本数（有效内容条数）<5标「样本不足」不评级", "阈值1.15/0.85，n≥5"],
    ["PA-006", "选题推荐", "对每个月龄子段：①品类×子段矩阵中样本数≥5的格按PI降序取Top2品类；②从选题池筛该子段且品类命中Top2者，按成本升序取Top5", "Top2/Top5"],
    ["PA-007", "口径边界", "千次播放订单与千次播放GMV受SKU价格结构与品类商业属性影响，仅作商业参考不参与偏好判定；GMV已统一折人民币元；人群口径=全部内容目标人群为亲子主力妈妈", "参考指标"],
]
write_table(wb, "分析口径", "分析口径与阈值 PA-001~007", ["规则号", "规则名称", "规则内容", "参数/阈值"],
            PA_RULES, [12, 18, 95, 30],
            notes="全部指标与判定必须可由附件01~03按本口径独立复算。")
# 主题→品类映射
map_rows = [[t["name"], t["cat"]] for t in TOPICS]
write_table(wb, "主题品类映射", "主题→内容品类映射（20主题→5品类）",
            ["主题", "内容品类"], map_rows, [36, 12],
            notes="品类×月龄子段矩阵按内容品类分组；主题为内容明细标签，映射为固定口径。")
# 月龄子段定义
seg_rows = [
    ["孕晚期", "孕28周及以后至预产期", "决策期：重科普/测评/育儿攻略，直播切片与生活方式偏好弱"],
    ["新生儿0-6月", "宝宝出生至6月龄", "使用期：重直播切片/测评/科普，痛点响应强"],
    ["婴儿6-12月", "宝宝6-12月龄", "成长期：重育儿攻略/直播切片/科普"],
    ["幼儿1-3岁", "宝宝1-3周岁", "陪伴期：重生活方式/育儿攻略，科普与直播切片偏好回落"],
]
write_table(wb, "月龄子段定义", "宝宝月龄子段定义（亲子主力妈妈内部细分）",
            ["月龄子段", "定义", "内容消费特征"], seg_rows, [14, 30, 60],
            notes="四个人群子段同属亲子主力妈妈（25-35岁一二线城市），为内容投放目标标签的细分维度。")
save_wb(wb, os.path.join(ATT, "附件05_分析口径与阈值.xlsx"))

# ============================================================
# 6. 交付物
# ============================================================
wb = openpyxl.Workbook()

# Sheet1 品类偏好总榜
rows = []
for cat in CATS:
    c = CAT_RESULT[cat]
    rows.append([cat, c["n"], c["imp"], round(c["rates"]["comp"], 4), round(c["rates"]["fav"], 4),
                 round(c["rates"]["com"], 4), round(c["rates"]["sha"], 4),
                 round(c["pi"], 3), round(c["ci_lo"], 3), round(c["ci_hi"], 3),
                 c["sig"], c["strength"], c.get("rank", "—")])
write_table(wb, "品类偏好总榜", f"{BRAND}{AUDIENCE}内容品类偏好总榜（有效样本{N_VALID}条）",
            ["内容品类", "样本数", "总曝光", "完播率", "收藏率", "评论率", "分享率",
             "偏好指数PI", "CI下限", "CI上限", "显著性", "强度判定", "排名"],
            rows, [10, 8, 11, 10, 10, 10, 10, 11, 9, 9, 10, 10, 8],
            notes=f"PI=Σw_i×(r_gi/r_i)，w=(完播0.40/收藏0.30/评论0.20/分享0.10)；基准率："
                  f"完播{BASE_RATES['comp']:.4f}/收藏{BASE_RATES['fav']:.4f}/评论{BASE_RATES['com']:.4f}/分享{BASE_RATES['sha']:.4f}；"
                  "95%CI=PI±1.96×SE（delta方法）；判定阈值PI≥1.15高/≤0.85低，n<5样本不足。")

# Sheet2 品类×月龄子段矩阵
rows = []
for seg in SEGS:
    for cat in CATS:
        key = (seg, cat)
        if key not in CELL_RESULT:
            rows.append([seg, cat, 0, 0, "—", "—", "—", "—", "—", "—", "—", "样本不足"])
            continue
        c = CELL_RESULT[key]
        rows.append([seg, cat, c["n"], c["imp"], round(c["rates"]["comp"], 4),
                     round(c["rates"]["fav"], 4), round(c["rates"]["com"], 4), round(c["rates"]["sha"], 4),
                     round(c["pi"], 3), round(c["ci_lo"], 3), round(c["ci_hi"], 3),
                     c["sig"], c["strength"]])
write_table(wb, "品类×月龄子段矩阵", "品类×宝宝月龄子段偏好矩阵（有效样本）",
            ["月龄子段", "内容品类", "样本数", "总曝光", "完播率", "收藏率", "评论率", "分享率",
             "偏好指数PI", "CI下限", "CI上限", "显著性", "强度判定"],
            rows, [12, 10, 8, 11, 10, 10, 10, 10, 11, 9, 9, 10, 10],
            notes="同Sheet1口径；样本数<5标「样本不足」不评级不做显著性判定。")

# Sheet3 品类×渠道基准
rows = []
for ch_code in ["XHS", "DY", "SPH", "GZH"]:
    for cat in CH[ch_code]["cats"]:
        key = (ch_code, cat)
        if key not in CHCAT_RESULT:
            continue
        c = CHCAT_RESULT[key]
        if c["n"] < MIN_N:
            continue
        rows.append([CH_NAME[ch_code], cat, c["n"], c["imp"], round(c["rates"]["comp"], 4),
                     round(c["rates"]["fav"], 4), round(c["rates"]["com"], 4), round(c["rates"]["sha"], 4),
                     round(c["order_rate"] * 1000, 3), round(c["gmv1000"], 1)])
write_table(wb, "品类×渠道基准", "品类×渠道表现基准（样本数≥5）",
            ["渠道", "内容品类", "样本数", "总曝光", "完播率", "收藏率", "评论率", "分享率",
             "千次播放订单", "千次播放GMV(元)"],
            rows, [10, 10, 8, 11, 10, 10, 10, 10, 13, 15],
            notes="千次播放订单=归因订单/曝光×1000；千次播放GMV=GMV/曝光×1000；仅作商业参考不参与偏好判定。")

# Sheet4 偏好结论与选题推荐
rows = []
for seg in SEGS:
    rec = RECS[seg]
    top_str = "、".join(f"{cat}(PI{rec['top_pi'][cat]})" for cat in rec["top_cats"])
    rec_str = "；".join(f"{t['id']}:{t['title']}({t['cat']},{t['ch']},¥{t['cost']})"
                       for t in rec["rec"]) or "无命中"
    rows.append([seg, top_str, rec["pool_n"], rec["matched_n"], rec_str])
write_table(wb, "偏好结论与选题推荐", "四个月龄子段偏好结论与2026年1月选题推荐",
            ["月龄子段", "互动偏好Top2品类", "选题池候选数", "品类命中数", "推荐选题(编号:方向/品类/渠道/成本)"],
            rows, [12, 30, 11, 10, 100],
            notes="Top2品类=品类×子段矩阵中样本数≥5格按PI降序前2；推荐选题=选题池该子段且品类命中Top2者按成本升序Top5（PA-006）。")

# Sheet5 口径与数据质量说明
funnel_rows = [
    ["分析窗口", "2025-09-01~2025-11-30（92天）"],
    ["原始记录", f"{N_RAW}条"],
    ["剔除-测试", f"{excl['测试']}条（CD-004）"],
    ["剔除-投流", f"{excl['投流']}条（CD-002）"],
    ["剔除-低质", f"{excl['低质']}条（CD-003）"],
    ["剔除-低曝光", f"{excl['低曝光']}条（CD-005，曝光<{MIN_IMP}）"],
    ["有效样本", f"{N_VALID}条"],
    ["指标口径", "完播率=完播数/曝光；收藏率=收藏数/曝光；评论率=评论数/曝光；分享率=分享数/曝光；分母均为曝光"],
    ["偏好指数", "PI=Σw_i×(r_gi/r_i)，w=(完播0.40/收藏0.30/评论0.20/分享0.10)；基准=全有效样本加权率"],
    ["显著性", "95%CI=PI±1.96×SE（delta方法，binomial近似）；CI不含1.0判显著；样本数<5不评级"],
    ["强度判定", "PI≥1.15偏好高、≤0.85偏好低、其余中性；样本数<5标样本不足"],
    ["千次播放GMV用途", "仅作商业参考不参与偏好判定——受SKU价格结构与品类商业属性影响"],
    ["选题推荐规则", "PA-006：品类×子段Top2品类+选题池品类命中按成本升序Top5"],
    ["数据质量差异", "附件04 Q3清单预估低曝光约70条，实测剔除数以本表为准（如实标注差异）"],
    ["口径局限", "CI采用独立近似未计入内容间聚集效应，区间偏窄；显著性为辅助判定，品类取舍以强度与业务约束为准"],
]
write_table(wb, "口径与数据质量说明", "分析口径与数据质量说明", ["项目", "说明"], funnel_rows, [18, 120])
save_wb(wb, os.path.join(DEL, f"{BRAND}亲子主力妈妈内容品类偏好分析报告.xlsx"))

# ============================================================
# 7. stats.json
# ============================================================
def brief(c):
    return {"n": c["n"], "imp": c["imp"],
            "rates": {m: round(c["rates"][m], 5) for m in METRICS},
            "like_rate": round(c["like_rate"], 5), "order_rate": round(c["order_rate"], 6),
            "pi": round(c["pi"], 4), "se": round(c["se"], 5),
            "ci_lo": round(c["ci_lo"], 4), "ci_hi": round(c["ci_hi"], 4),
            "sig": c["sig"], "strength": c["strength"]}


stats = {
    "tid": TID, "brand": BRAND, "audience": AUDIENCE,
    "window": "2025-09-01~2025-11-30",
    "n_raw": N_RAW, "n_valid": N_VALID, "n_excluded": N_EXCL,
    "excl_by_rule": {"测试": excl["测试"], "投流": excl["投流"], "低质": excl["低质"],
                     "低曝光": excl["低曝光"]},
    "baseline_rates": {m: round(BASE_RATES[m], 6) for m in METRICS},
    "baseline_like_rate": round(BASE_CELL["like_rate"], 6),
    "baseline_order_rate": round(BASE_CELL["order_rate"], 6),
    "baseline_o1000": round(BASE_CELL["orders"] / BASE_CELL["imp"] * 1000, 3),
    "baseline_gmv1000": round(BASE_CELL["gmv"] / BASE_CELL["imp"] * 1000, 2),
    "cat_board": {cat: {**brief(CAT_RESULT[cat]), "rank": CAT_RESULT[cat].get("rank")}
                  for cat in CATS},
    "cat_seg_matrix": {f"{seg}|{cat}": brief(CELL_RESULT[(seg, cat)])
                       for seg in SEGS for cat in CATS if (seg, cat) in CELL_RESULT},
    "cat_seg_empty": [f"{seg}|{cat}" for seg in SEGS for cat in CATS if (seg, cat) not in CELL_RESULT],
    "ch_cat": {f"{CH_NAME[ch]}|{cat}": brief(CHCAT_RESULT[(ch, cat)])
               for (ch, cat) in CHCAT_RESULT if CHCAT_RESULT[(ch, cat)]["n"] >= MIN_N},
    "recommendations": {seg: {"top_cats": RECS[seg]["top_cats"],
                              "top_pi": RECS[seg]["top_pi"],
                              "pool_n": RECS[seg]["pool_n"],
                              "matched_n": RECS[seg]["matched_n"],
                              "rec_ids": [t["id"] for t in RECS[seg]["rec"]]}
                        for seg in SEGS},
    "dq_discrepancy": {"claimed_lowimp": 70, "actual_lowimp": excl["低曝光"]},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# ---- 控制台摘要 ----
print(f"{TID}: raw={N_RAW} valid={N_VALID} excl={dict(excl)}")
print("baseline rates:", {m: round(BASE_RATES[m], 5) for m in METRICS},
      "o1000=", round(BASE_CELL["orders"] / BASE_CELL["imp"] * 1000, 3),
      "gmv1000=", round(BASE_CELL["gmv"] / BASE_CELL["imp"] * 1000, 2))
print("category board:")
for cat in CATS:
    c = CAT_RESULT[cat]
    print(f"  {cat}: n={c['n']} PI={c['pi']:.3f} CI=[{c['ci_lo']:.3f},{c['ci_hi']:.3f}] "
          f"{c['sig']}/{c['strength']} rank={c.get('rank')}")
print("smallest cells:")
for (seg, cat), c in sorted(CELL_RESULT.items(), key=lambda x: x[1]["n"])[:6]:
    print(f"  {seg}|{cat}: n={c['n']} PI={c['pi']:.3f} {c['sig']}/{c['strength']}")
for seg in SEGS:
    r = RECS[seg]
    print(f"rec {seg}: top={r['top_cats']} pool={r['pool_n']} matched={r['matched_n']} -> {[t['id'] for t in r['rec']]}")
