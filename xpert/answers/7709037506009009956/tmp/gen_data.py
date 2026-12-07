#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037506009009956 内容选题与排期工作流 > 分析目标受众内容偏好（P1，meta_hit=true）
场景：棉朵BloomBaby跨渠道受众偏好差异分析。小红书/抖音/视频号/公众号四渠道，
同一内容组跨渠道分发对比 + 渠道独有内容 + 五人群段×渠道交叉矩阵 +
偏好指数显著性判定（双比例z检验）+ 渠道内偏好校正 + 选题匹配推荐 + 口径复核。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成的明细重算写入 stats.json，不硬编码。
"""
import json
import math
import os
import random
import sys
from collections import defaultdict
from datetime import datetime, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title, WRAP  # noqa: E402

TID = "7709037506009009956"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
W0 = datetime(2025, 10, 1, 0, 0, 0)
W1 = datetime(2025, 12, 31, 23, 59, 59)
SEED = 20261001

MIN_IMP = 2000          # PA-002 单条内容曝光下限
MIN_N = 5               # PA-007 组合样本数下限
PI_HI, PI_LO = 1.15, 0.85
Z_CRIT = 1.96           # PA-006 双侧α=0.05
CHAN_ORDER = ["小红书", "抖音", "视频号", "公众号"]  # PA-007 并列判定顺序

CHANNELS = CHAN_ORDER
CCODE = {"小红书": "XHS", "抖音": "DY", "视频号": "SPH", "公众号": "OA"}
SEGMENTS = ["孕期新手", "婴幼儿妈", "学龄前妈", "银发祖辈", "男性陪伴者"]
SEG_W = [0.22, 0.30, 0.20, 0.15, 0.13]

CTYPES = ["图文笔记", "轮播图集", "短视频", "直播切片", "长视频", "图文长文"]
CHAN_TYPE_W = {
    "小红书": {"图文笔记": 0.38, "轮播图集": 0.24, "短视频": 0.28, "直播切片": 0.10},
    "抖音": {"短视频": 0.62, "直播切片": 0.28, "长视频": 0.10},
    "视频号": {"短视频": 0.48, "直播切片": 0.22, "长视频": 0.18, "图文笔记": 0.12},
    "公众号": {"图文长文": 0.58, "图文笔记": 0.27, "短视频": 0.15},
}
TYPE_ER = {"图文笔记": 1.00, "轮播图集": 1.05, "短视频": 1.15,
           "直播切片": 1.35, "长视频": 0.85, "图文长文": 0.45}
TYPE_ORD = {"图文笔记": 0.85, "轮播图集": 0.80, "短视频": 1.10,
            "直播切片": 1.25, "长视频": 0.85, "图文长文": 1.45}

# 渠道基准率：互动率 / 订单每千次曝光 / 曝光区间 / 点击率
CHAN_BASE = {
    "小红书": {"er": 0.075, "ord": 0.0011, "imp": (3000, 22000), "ctr": 0.042},
    "抖音": {"er": 0.065, "ord": 0.0013, "imp": (5000, 38000), "ctr": 0.038},
    "视频号": {"er": 0.048, "ord": 0.0019, "imp": (2500, 16000), "ctr": 0.033},
    "公众号": {"er": 0.030, "ord": 0.0026, "imp": (2200, 11000), "ctr": 0.048},
}

# 人群段×渠道亲和系数（互动率 / 订单率）——核心偏好信号
SEG_CHAN_ER = {
    "孕期新手": {"小红书": 1.30, "抖音": 1.00, "视频号": 0.85, "公众号": 0.70},
    "婴幼儿妈": {"小红书": 1.10, "抖音": 1.30, "视频号": 1.00, "公众号": 0.75},
    "学龄前妈": {"小红书": 0.85, "抖音": 0.95, "视频号": 1.20, "公众号": 1.00},
    "银发祖辈": {"小红书": 0.50, "抖音": 0.55, "视频号": 1.10, "公众号": 1.35},
    "男性陪伴者": {"小红书": 0.65, "抖音": 1.25, "视频号": 1.15, "公众号": 0.60},
}
SEG_CHAN_ORD = {
    "孕期新手": {"小红书": 1.10, "抖音": 1.20, "视频号": 0.95, "公众号": 1.30},
    "婴幼儿妈": {"小红书": 1.00, "抖音": 1.15, "视频号": 1.10, "公众号": 1.15},
    "学龄前妈": {"小红书": 0.85, "抖音": 0.95, "视频号": 1.20, "公众号": 1.35},
    "银发祖辈": {"小红书": 0.55, "抖音": 0.60, "视频号": 1.15, "公众号": 1.50},
    "男性陪伴者": {"小红书": 0.65, "抖音": 1.10, "视频号": 1.05, "公众号": 0.70},
}
# 人群段×主题大类转化亲和（订单率）——主题矩阵信号
SEG_GRP_ORD = {
    "孕期新手": {"痛点解决": 1.00, "使用教程": 1.10, "选购指南": 1.25, "安全教程": 1.30,
               "场景准备": 0.95, "场景灵感": 0.90, "亲子启蒙": 0.75, "促销": 0.80,
               "节日礼品": 0.85, "真实口碑": 1.00, "品牌信任": 1.15},
    "婴幼儿妈": {"痛点解决": 1.20, "使用教程": 1.20, "选购指南": 1.15, "安全教程": 1.05,
               "场景准备": 0.95, "场景灵感": 0.95, "亲子启蒙": 0.90, "促销": 1.00,
               "节日礼品": 1.00, "真实口碑": 1.10, "品牌信任": 1.00},
    "学龄前妈": {"痛点解决": 0.90, "使用教程": 1.00, "选购指南": 1.00, "安全教程": 0.90,
               "场景准备": 1.25, "场景灵感": 1.00, "亲子启蒙": 1.30, "促销": 1.00,
               "节日礼品": 1.20, "真实口碑": 1.05, "品牌信任": 0.95},
    "银发祖辈": {"痛点解决": 0.80, "使用教程": 1.05, "选购指南": 0.90, "安全教程": 1.00,
               "场景准备": 1.10, "场景灵感": 1.10, "亲子启蒙": 1.25, "促销": 0.85,
               "节日礼品": 1.15, "真实口碑": 1.20, "品牌信任": 1.20},
    "男性陪伴者": {"痛点解决": 1.05, "使用教程": 0.95, "选购指南": 1.10, "安全教程": 0.90,
               "场景准备": 1.00, "场景灵感": 1.00, "亲子启蒙": 0.95, "促销": 1.15,
               "节日礼品": 0.90, "真实口碑": 1.15, "品牌信任": 1.20},
}
# 单渠道内容的渠道产出体量亲和（与偏好无关，只决定内容铺到哪）
SEG_CHAN_VOL = {
    "孕期新手": {"小红书": 0.35, "抖音": 0.25, "视频号": 0.22, "公众号": 0.18},
    "婴幼儿妈": {"小红书": 0.30, "抖音": 0.30, "视频号": 0.22, "公众号": 0.18},
    "学龄前妈": {"小红书": 0.22, "抖音": 0.20, "视频号": 0.30, "公众号": 0.28},
    "银发祖辈": {"小红书": 0.12, "抖音": 0.10, "视频号": 0.30, "公众号": 0.48},
    "男性陪伴者": {"小红书": 0.15, "抖音": 0.35, "视频号": 0.32, "公众号": 0.18},
}

# 主题 → (主题大类, 品类, 权重)
THEMES = [
    ("纸尿裤渗漏实测", "痛点解决", "纸尿裤", 1.2),
    ("吃手期安抚技巧", "痛点解决", "洗护", 0.8),
    ("夜奶睡眠攻略", "使用教程", "奶粉", 1.0),
    ("辅食机食谱", "使用教程", "辅食", 1.0),
    ("辅食添加顺序", "使用教程", "辅食", 0.8),
    ("婴儿车选购指南", "选购指南", "出行装备", 1.1),
    ("安全座椅安装教程", "安全教程", "出行装备", 0.9),
    ("新生儿必备清单", "选购指南", "纸尿裤", 1.0),
    ("开学季准备清单", "场景准备", "玩具", 0.9),
    ("换季衣物收纳", "场景灵感", "洗护", 0.7),
    ("早教启蒙游戏", "亲子启蒙", "玩具", 0.9),
    ("亲子阅读共建", "亲子启蒙", "玩具", 0.8),
    ("双11爆款清单", "促销", "奶粉", 1.1),
    ("双11预售攻略", "促销", "纸尿裤", 0.9),
    ("圣诞亲子手工", "节日礼品", "玩具", 0.8),
    ("年货节礼盒指南", "节日礼品", "辅食", 0.9),
    ("买家秀UGC征集", "真实口碑", "纸尿裤", 0.8),
    ("达人横评对比", "真实口碑", "奶粉", 0.9),
    ("面料溯源实验", "品牌信任", "纸尿裤", 0.7),
    ("带娃出行装备测评", "选购指南", "出行装备", 0.8),
]
TOPIC_GROUP = {t[0]: t[1] for t in THEMES}
TOPIC_CAT = {t[0]: t[2] for t in THEMES}
THEME_NAMES = [t[0] for t in THEMES]
THEME_W = [t[3] for t in THEMES]

CAT_CODE = {"纸尿裤": "NB", "奶粉": "MLK", "辅食": "FD", "洗护": "WH", "玩具": "TY", "出行装备": "TB"}
CAT_PRICE = {"纸尿裤": 120, "奶粉": 350, "辅食": 80, "洗护": 150, "玩具": 200, "出行装备": 400}

# 多渠道内容组的渠道组合模式（权重）
MULTI_PATTERNS = [
    (("小红书", "抖音", "视频号", "公众号"), 0.20),
    (("小红书", "抖音", "视频号"), 0.18),
    (("抖音", "视频号", "公众号"), 0.13),
    (("小红书", "抖音", "公众号"), 0.11),
    (("小红书", "视频号", "公众号"), 0.07),
    (("抖音", "视频号"), 0.12),
    (("小红书", "公众号"), 0.11),
    (("小红书", "抖音"), 0.05),
    (("视频号", "公众号"), 0.03),
]
N_MULTI_GROUPS = 70
N_SINGLE_GROUPS = 430
LOW_IMP = (500, 1999)   # PA-002 剔除区间（人为注入）

rng = random.Random(SEED)
WSPAN = (W1 - W0).total_seconds()


def rand_dt():
    return W0 + timedelta(seconds=rng.randrange(int(WSPAN)))


def wchoice(items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def pick_type(ch):
    d = CHAN_TYPE_W[ch]
    return wchoice(list(d), list(d.values()))


def pick_theme():
    return wchoice(THEME_NAMES, THEME_W)


def pick_segment():
    return wchoice(SEGMENTS, SEG_W)


def sku_for(cat):
    return f"{CAT_CODE[cat]}-{rng.randrange(10, 99)}"


# ============================================================
# 1. 生成内容组与记录
# ============================================================
records = []          # 每条 = 一个渠道上的一个内容
_seq_cid = [0]
_seq_gid = [0]


def new_gid():
    _seq_gid[0] += 1
    return f"GRP{_seq_gid[0]:03d}"


def new_cid():
    _seq_cid[0] += 1
    return f"CT{_seq_cid[0]:05d}"


def gen_metrics(ch, ctype, seg, cat, tgroup, imp_boost=1.0, force_low=False):
    base = CHAN_BASE[ch]
    lo, hi = base["imp"]
    imp = int(rng.uniform(lo, hi) * imp_boost)
    if force_low:
        imp = rng.randrange(LOW_IMP[0], LOW_IMP[1] + 1)
    er = base["er"] * TYPE_ER[ctype] * SEG_CHAN_ER[seg][ch] * rng.uniform(0.72, 1.32)
    inter = int(round(imp * er))
    like_r = rng.uniform(0.66, 0.74)
    com_r = rng.uniform(0.17, 0.23)
    likes = int(round(inter * like_r))
    comments = int(round(inter * com_r))
    shares = max(0, inter - likes - comments)
    ctr = base["ctr"] * rng.uniform(0.80, 1.25)
    clicks = int(round(imp * ctr))
    ord_rate = (base["ord"] * TYPE_ORD[ctype] * SEG_CHAN_ORD[seg][ch]
                * SEG_GRP_ORD[seg][tgroup] * rng.uniform(0.55, 1.60))
    orders = int(round(imp * ord_rate))
    gmv = int(round(orders * CAT_PRICE[cat] * rng.uniform(0.75, 1.35))) if orders > 0 else 0
    return {"imp": imp, "likes": likes, "comments": comments, "shares": shares,
            "clicks": clicks, "orders": orders, "gmv": gmv, "inter": inter}


def add_record(gid, ch, seg, theme, boost=1.0, force_low=False, pub=None):
    ctype = pick_type(ch)
    cat = TOPIC_CAT[theme]
    tgroup = TOPIC_GROUP[theme]
    m = gen_metrics(ch, ctype, seg, cat, tgroup, imp_boost=boost, force_low=force_low)
    records.append({
        "cid": new_cid(), "gid": gid, "ch": ch, "ctype": ctype, "theme": theme,
        "tgroup": TOPIC_GROUP[theme], "seg": seg, "sku": sku_for(cat),
        "pub": pub or rand_dt(), **m,
    })
    return records[-1]


# --- 多渠道内容组 ---
pats, pat_w = zip(*MULTI_PATTERNS)
for _ in range(N_MULTI_GROUPS):
    seg = pick_segment()
    theme = pick_theme()
    gid = new_gid()
    chans = wchoice(list(pats), list(pat_w))
    base_dt = rand_dt()
    for ch in chans:
        n_pieces = 1 if rng.random() < 0.72 else 2
        for k in range(n_pieces):
            pub = base_dt + timedelta(days=rng.randrange(-4, 5), hours=rng.randrange(-8, 9))
            if pub < W0:
                pub = W0 + timedelta(hours=rng.randrange(1, 48))
            if pub > W1:
                pub = W1 - timedelta(hours=rng.randrange(1, 48))
            add_record(gid, ch, seg, theme, boost=rng.uniform(1.2, 1.8), pub=pub)

# --- 渠道独有内容组（单渠道） ---
for _ in range(N_SINGLE_GROUPS):
    seg = pick_segment()
    theme = pick_theme()
    gid = new_gid()
    vw = SEG_CHAN_VOL[seg]
    ch = wchoice(list(vw), list(vw.values()))
    # 约7%的独有内容为低曝光记录（PA-002 剔除对象）
    force_low = rng.random() < 0.075
    add_record(gid, ch, seg, theme, force_low=force_low)

raw_n = len(records)

# ============================================================
# 2. 数据质量问题注入（附件05 R1~R8 对应）
# ============================================================
single_recs = [r for r in records if sum(1 for x in records if x["gid"] == r["gid"]) == 1]

# R1 重复发布：4对同内容ID同渠道重复记录（指标轻微漂移，保留曝光高者）
dup_src = rng.sample(single_recs, 4)
dup_removed_meta = []
for src in dup_src:
    dup = dict(src)
    dup["imp"] = int(src["imp"] * rng.uniform(0.82, 0.97))   # 重复行曝光更低→被规则剔除
    dup["inter"] = int(src["inter"] * rng.uniform(0.8, 1.0))
    dup["likes"] = int(dup["inter"] * 0.70)
    dup["comments"] = int(dup["inter"] * 0.20)
    dup["shares"] = max(0, dup["inter"] - dup["likes"] - dup["comments"])
    dup["clicks"] = int(src["clicks"] * rng.uniform(0.85, 1.0))
    dup["orders"] = int(src["orders"] * rng.uniform(0.8, 1.0))
    dup["gmv"] = int(dup["orders"] * CAT_PRICE[TOPIC_CAT[src["theme"]]] * rng.uniform(0.8, 1.2))
    dup["cid"] = src["cid"]          # 同一内容ID
    dup["gid"] = src["gid"]
    records.append(dup)
    dup_removed_meta.append(src["cid"])

# R2 人群段标签缺失：6条独有内容标"未标注"
label_missing_cids = []
for r in rng.sample(single_recs, 6):
    if r["cid"] in dup_removed_meta:
        continue
    r["seg"] = "未标注"
    label_missing_cids.append(r["cid"])

# R4 归因订单>点击异常：2条按原值保留。
# 选点击量小（<400）的记录且落在样本数≥20的稠密格，避免单条异常主导稀疏格聚合。
_cell_n = defaultdict(int)
for r in records:
    _cell_n[(r["seg"], r["ch"])] += 1
_dense_pool = [r for r in records if r["clicks"] < 400 and _cell_n[(r["seg"], r["ch"])] >= 20]
abn_cids = []
for r in rng.sample(_dense_pool, 2):
    r["orders"] = r["clicks"] + rng.randrange(1, 4)
    r["gmv"] = int(r["orders"] * CAT_PRICE[TOPIC_CAT[r["theme"]]] * rng.uniform(0.9, 1.2))
    abn_cids.append(r["cid"])

# R5 GMV缺失：15条 GMV_元 留空（None）
gmv_missing_cids = []
for r in rng.sample(records, 15):
    r["gmv"] = None
    gmv_missing_cids.append(r["cid"])

raw_n = len(records)

# ============================================================
# 3. 清洗求解（PA-002 / R1~R3）
# ============================================================
def solve():
    # R1 去重：同内容ID同渠道保留曝光最高者
    best = {}
    for r in records:
        key = (r["cid"], r["ch"])
        if key not in best or r["imp"] > best[key]["imp"]:
            best[key] = r
    dedup_kept = list(best.values())
    n_dedup_removed = len(records) - len(dedup_kept)
    # R2 人群段标签
    labeled = [r for r in dedup_kept if r["seg"] in SEGMENTS]
    n_label_removed = len(dedup_kept) - len(labeled)
    # PA-002/R3 曝光下限
    valid = [r for r in labeled if r["imp"] >= MIN_IMP]
    n_low_removed = len(labeled) - len(valid)
    return {"raw": len(records), "dedup_removed": n_dedup_removed,
            "label_removed": n_label_removed, "low_removed": n_low_removed,
            "valid": valid}


S = solve()
valid = S["valid"]

# ============================================================
# 4. 基准与矩阵计算
# ============================================================
def agg(rows):
    a = {"n": 0, "imp": 0, "inter": 0, "likes": 0, "comments": 0, "shares": 0,
         "clicks": 0, "orders": 0, "gmv": 0}
    for r in rows:
        a["n"] += 1
        a["imp"] += r["imp"]
        a["inter"] += r["inter"]
        a["likes"] += r["likes"]
        a["comments"] += r["comments"]
        a["shares"] += r["shares"]
        a["clicks"] += r["clicks"]
        a["orders"] += r["orders"]
        a["gmv"] += (r["gmv"] or 0)
    return a


def metrics_of(a):
    return {
        "n": a["n"], "imp": a["imp"], "inter": a["inter"],
        "er": a["inter"] / a["imp"] if a["imp"] else 0,
        "ctr": a["clicks"] / a["imp"] if a["imp"] else 0,
        "cvr": a["orders"] / a["clicks"] if a["clicks"] else 0,
        "ord": a["orders"],
        "o1000": a["orders"] / a["imp"] * 1000 if a["imp"] else 0,
        "gmv1000": a["gmv"] / a["imp"] * 1000 if a["imp"] else 0,
    }


def z_test(x1, n1, x2, n2):
    """双比例z检验：p1=x1/n1 vs p2=x2/n2（p2为基准总体）"""
    if n1 <= 0 or n2 <= 0:
        return 0.0
    p1 = x1 / n1
    p2 = x2 / n2
    p = (x1 + x2) / (n1 + n2)
    se = math.sqrt(p * (1 - p) * (1 / n1 + 1 / n2))
    if se <= 0:
        return 0.0
    return (p1 - p2) / se


def rating(pi, z, n):
    if n < MIN_N:
        return "样本不足"
    if pi >= PI_HI and z >= Z_CRIT:
        return "偏好高"
    if pi <= PI_LO and z <= -Z_CRIT:
        return "偏好低"
    return "中性"


# 全人群基准
G = agg(valid)
GM = metrics_of(G)
TOT_ER = GM["er"]
TOT_O1000 = GM["o1000"]
TOT_ORD_RATE = G["orders"] / G["imp"]

# 渠道基准
chan_rows = {}
for ch in CHANNELS:
    rows = [r for r in valid if r["ch"] == ch]
    a = agg(rows)
    chan_rows[ch] = {"a": a, "m": metrics_of(a)}

# ---- Matrix A: 人群段×渠道（渠道内PI为判定基准） ----
matrix_a = {}   # (seg,ch) -> detail
for seg in SEGMENTS:
    for ch in CHANNELS:
        rows = [r for r in valid if r["seg"] == seg and r["ch"] == ch]
        a = agg(rows)
        m = metrics_of(a)
        cb = chan_rows[ch]
        # 全人群PI（绝对表现）
        pi_er_g = m["er"] / TOT_ER if TOT_ER else 0
        pi_ord_g = m["o1000"] / TOT_O1000 if TOT_O1000 else 0
        # 渠道内PI（相对偏好，判定基准）
        cbm = cb["m"]
        pi_er_c = m["er"] / cbm["er"] if cbm["er"] else 0
        pi_ord_c = m["o1000"] / cbm["o1000"] if cbm["o1000"] else 0
        # z检验 vs 渠道基准（互动=inter/imp，转化=orders/imp）
        z_er = z_test(a["inter"], a["imp"], cb["a"]["inter"], cb["a"]["imp"])
        z_ord = z_test(a["orders"], a["imp"], cb["a"]["orders"], cb["a"]["imp"])
        r_er = rating(pi_er_c, z_er, a["n"])
        r_ord = rating(pi_ord_c, z_ord, a["n"])
        matrix_a[(seg, ch)] = {
            "n": a["n"], "imp": a["imp"], "inter": a["inter"], "er": m["er"],
            "ctr": m["ctr"], "ord": a["orders"], "o1000": m["o1000"],
            "gmv1000": m["gmv1000"],
            "pi_er_g": pi_er_g, "pi_ord_g": pi_ord_g,
            "pi_er_c": pi_er_c, "pi_ord_c": pi_ord_c,
            "z_er": z_er, "z_ord": z_ord, "r_er": r_er, "r_ord": r_ord,
        }

# ---- Matrix B: 人群段×内容类型（全人群基准） ----
matrix_b = {}
for seg in SEGMENTS:
    for ct in CTYPES:
        rows = [r for r in valid if r["seg"] == seg and r["ctype"] == ct]
        if not rows:
            continue
        a = agg(rows)
        m = metrics_of(a)
        pi_er = m["er"] / TOT_ER if TOT_ER else 0
        pi_ord = m["o1000"] / TOT_O1000 if TOT_O1000 else 0
        z_er = z_test(a["inter"], a["imp"], G["inter"], G["imp"])
        z_ord = z_test(a["orders"], a["imp"], G["orders"], G["imp"])
        matrix_b[(seg, ct)] = {
            "n": a["n"], "imp": a["imp"], "inter": a["inter"], "er": m["er"],
            "ord": a["orders"], "o1000": m["o1000"], "gmv1000": m["gmv1000"],
            "pi_er": pi_er, "pi_ord": pi_ord, "z_er": z_er, "z_ord": z_ord,
            "r_er": rating(pi_er, z_er, a["n"]), "r_ord": rating(pi_ord, z_ord, a["n"]),
        }

# ---- Matrix C: 主题大类×人群段（全人群基准，转化向） ----
matrix_c = {}
for seg in SEGMENTS:
    for tg in sorted(set(TOPIC_GROUP.values())):
        rows = [r for r in valid if r["seg"] == seg and r["tgroup"] == tg]
        if not rows:
            continue
        a = agg(rows)
        m = metrics_of(a)
        pi_ord = m["o1000"] / TOT_O1000 if TOT_O1000 else 0
        z_ord = z_test(a["orders"], a["imp"], G["orders"], G["imp"])
        matrix_c[(seg, tg)] = {
            "n": a["n"], "imp": a["imp"], "ord": a["orders"], "o1000": m["o1000"],
            "gmv1000": m["gmv1000"], "pi_ord": pi_ord, "z_ord": z_ord,
            "r_ord": rating(pi_ord, z_ord, a["n"]),
        }

# ---- Matrix D: 渠道×内容类型基准 ----
matrix_d = {}
for ch in CHANNELS:
    for ct in CTYPES:
        rows = [r for r in valid if r["ch"] == ch and r["ctype"] == ct]
        if len(rows) < MIN_N:
            continue
        a = agg(rows)
        m = metrics_of(a)
        matrix_d[(ch, ct)] = {"n": a["n"], "imp": a["imp"], "inter": a["inter"],
                              "er": m["er"], "ord": a["orders"], "o1000": m["o1000"],
                              "gmv1000": m["gmv1000"]}

# ---- 同内容跨渠道对比 ----
groups = defaultdict(list)
for r in valid:
    groups[r["gid"]].append(r)

def chan_rank_key(cell, mode):
    # mode='ord' 转化最优 / 'er' 互动最优；并列→另一指标→渠道序
    if mode == "ord":
        return (-cell["o1000"], -cell["er"], CHAN_ORDER.index(cell["ch"]))
    return (-cell["er"], -cell["o1000"], CHAN_ORDER.index(cell["ch"]))


multi_groups = {}   # gid -> {ch: agg}
for gid, rows in groups.items():
    chans = sorted(set(r["ch"] for r in rows), key=CHAN_ORDER.index)
    if len(chans) < 2:
        continue
    per = {}
    for ch in chans:
        crows = [r for r in rows if r["ch"] == ch]
        a = agg(crows)
        m = metrics_of(a)
        per[ch] = {"ch": ch, "n": a["n"], "imp": a["imp"], "inter": a["inter"],
                   "er": m["er"], "ord": a["orders"], "o1000": m["o1000"],
                   "types": sorted(set(r["ctype"] for r in crows))}
    best_ord = min(per.values(), key=lambda c: chan_rank_key(c, "ord"))
    best_er = min(per.values(), key=lambda c: chan_rank_key(c, "er"))
    seg = rows[0]["seg"]
    tgroup = rows[0]["tgroup"]
    theme = rows[0]["theme"]
    multi_groups[gid] = {"seg": seg, "tgroup": tgroup, "theme": theme,
                         "per": per, "best_ord": best_ord["ch"], "best_er": best_er["ch"]}

# 主题大类×渠道最优统计
adapt_rows = []
for tg in sorted(set(TOPIC_GROUP.values())):
    gids = [g for g, d in multi_groups.items() if d["tgroup"] == tg]
    if not gids:
        continue
    row = {"tgroup": tg, "n_groups": len(gids)}
    for mode in ("best_ord", "best_er"):
        cnt = defaultdict(int)
        for gid in gids:
            cnt[multi_groups[gid][mode]] += 1
        for ch in CHANNELS:
            row[f"{mode}_{ch}"] = cnt.get(ch, 0)
    adapt_rows.append(row)

# 渠道独有内容（有效记录仅单渠道的组）
exclusive = {}
for ch in CHANNELS:
    rows = []
    for gid, rs in groups.items():
        chans = set(r["ch"] for r in rs)
        if chans == {ch}:
            rows.extend(rs)
    a = agg(rows)
    exclusive[ch] = {"groups": sum(1 for gid, rs in groups.items()
                                   if set(r["ch"] for r in rs) == {ch}),
                     "a": a, "m": metrics_of(a)}

# ---- 受众画像基数（附件02） ----
# 人群盘相对规模 × 渠道触达权重
SEG_BASE_W = {"孕期新手": 70, "婴幼儿妈": 100, "学龄前妈": 60, "银发祖辈": 35, "男性陪伴者": 30}
CHAN_FAN_W = {"小红书": 1.00, "抖音": 1.30, "视频号": 0.80, "公众号": 0.60}
audience = []
for ch in CHANNELS:
    for seg in SEGMENTS:
        fans = int(round(SEG_BASE_W[seg] * CHAN_FAN_W[ch] * 5200 * rng.uniform(0.85, 1.15)))
        reach = int(round(fans * rng.uniform(0.28, 0.42)))
        buyers = int(round(reach * rng.uniform(0.020, 0.045)))
        audience.append({"ch": ch, "seg": seg, "fans": fans, "reach": reach, "buyers": buyers})
audience_map = {(a["ch"], a["seg"]): a for a in audience}

# ---- 选题推荐（PA-009） ----
# 选题池生成（附件03）：每人群段约6条
TOPIC_POOL = []
_tseq = [0]
POOL_SEG_W = {"孕期新手": 0.24, "婴幼儿妈": 0.26, "学龄前妈": 0.20,
              "银发祖辈": 0.15, "男性陪伴者": 0.15}
POOL_THEMES = [
    # (选题方向, 内容类型, 建议渠道, 品类, 成本区间)
    ("年货节纸尿裤囤货清单", "图文笔记", "小红书", "纸尿裤", (300, 700)),
    ("孕期营养餐一周食谱", "图文长文", "公众号", "辅食", (400, 800)),
    ("宝宝辅食机实测对比", "短视频", "抖音", "辅食", (800, 1600)),
    ("安全座椅安装避坑指南", "长视频", "视频号", "出行装备", (1500, 3000)),
    ("新生儿必备好物合集", "轮播图集", "小红书", "纸尿裤", (300, 600)),
    ("双11直播切片复盘", "直播切片", "抖音", "奶粉", (500, 1000)),
    ("银发祖辈带娃经验谈", "图文长文", "公众号", "洗护", (300, 600)),
    ("亲子早教手指游戏", "短视频", "抖音+视频号", "玩具", (600, 1200)),
    ("婴儿车选购避坑指南", "长视频", "视频号", "出行装备", (1800, 3200)),
    ("夜奶睡眠训练攻略", "图文长文", "公众号", "奶粉", (350, 700)),
    ("开学季识字玩具推荐", "图文笔记", "小红书", "玩具", (350, 700)),
    ("面料亲肤实测实验", "短视频", "抖音", "纸尿裤", (700, 1400)),
    ("买家真实反馈合集", "轮播图集", "小红书", "奶粉", (250, 550)),
    ("年货节礼盒开箱", "短视频", "抖音+视频号", "辅食", (600, 1100)),
    ("奶粉冲泡水温教程", "图文笔记", "小红书", "奶粉", (200, 450)),
    ("洗护产品温和度横评", "长视频", "视频号", "洗护", (1400, 2600)),
    ("辅食添加顺序科普", "图文长文", "公众号", "辅食", (300, 650)),
    ("出行装备收纳技巧", "短视频", "抖音", "出行装备", (500, 950)),
    ("圣诞亲子手工DIY", "短视频", "抖音+视频号", "玩具", (550, 1050)),
    ("孕期瑜伽跟练", "长视频", "视频号", "洗护", (1200, 2400)),
    ("纸尿裤尺码对照表", "图文笔记", "小红书", "纸尿裤", (200, 400)),
    ("儿童防走失背包测评", "长视频", "视频号", "出行装备", (1600, 3000)),
    ("辅食机清洗教程", "短视频", "抖音", "辅食", (450, 850)),
    ("亲子阅读共建计划", "图文长文", "公众号", "玩具", (300, 620)),
    ("玩具收纳分类方案", "轮播图集", "小红书", "玩具", (250, 500)),
    ("奶粉便携分装攻略", "图文笔记", "小红书", "奶粉", (220, 480)),
    ("视频号直播预热话术", "直播切片", "视频号", "纸尿裤", (400, 800)),
    ("双12满减攻略汇总", "图文长文", "公众号", "奶粉", (280, 560)),
    ("洗护成分党避雷", "长视频", "视频号", "洗护", (1300, 2500)),
    ("宝宝湿巾对比实测", "短视频", "抖音", "洗护", (500, 950)),
    ("安全座椅法规解读", "图文长文", "公众号", "出行装备", (320, 640)),
    ("婴儿辅食机推荐榜", "轮播图集", "小红书", "辅食", (380, 720)),
]
for i, (d, ct, chans, cat, (c1, c2)) in enumerate(POOL_THEMES, 1):
    seg = wchoice(list(POOL_SEG_W), list(POOL_SEG_W.values()))
    cost = rng.randrange(c1, c2 + 1, 10)
    TOPIC_POOL.append({"tid": f"T{i:02d}", "desc": d, "ctype": ct, "chans": chans,
                       "seg": seg, "cat": cat, "cost": cost})

# PA-009 推荐计算
recommendations = {}
for seg in SEGMENTS:
    # 互动Top2渠道 = 该段渠道格(n≥5)按渠道内互动PI_er降序Top2
    elig = [(ch, matrix_a[(seg, ch)]) for ch in CHANNELS if matrix_a[(seg, ch)]["n"] >= MIN_N]
    er_rank = sorted(elig, key=lambda x: -x[1]["pi_er_c"])[:2]
    ord_rank = sorted(elig, key=lambda x: -x[1]["pi_ord_c"])[:2]
    top_ch_er_names = [x[0] for x in er_rank]
    top_ch_ord_names = [x[0] for x in ord_rank]
    top_ch_set = set(top_ch_er_names) | set(top_ch_ord_names)
    # 互动Top2内容类型（全人群基准PI_er）
    tcells = [(ct, matrix_b[(seg, ct)]) for ct in CTYPES
              if (seg, ct) in matrix_b and matrix_b[(seg, ct)]["n"] >= MIN_N]
    top_types = [ct for ct, _ in sorted(tcells, key=lambda x: -x[1]["pi_er"])[:2]]
    pool = [t for t in TOPIC_POOL if t["seg"] == seg]
    matched = [t for t in pool
               if set(t["chans"].split("+")) & top_ch_set]
    matched.sort(key=lambda t: (0 if t["ctype"] in top_types else 1, t["cost"]))
    recommendations[seg] = {
        "top_ch_er": top_ch_er_names, "top_ch_ord": top_ch_ord_names,
        "top_types": top_types, "pool_n": len(pool), "matched": matched[:5],
        "matched_n": len(matched),
    }

# ============================================================
# 5. 写附件
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, notes=None, freeze=4):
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
    ws.freeze_panes = f"A{freeze}"
    return ws


def save_wb(wb, path):
    wb.save(path)


def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d")


# ---------- 附件01 跨渠道内容表现数据 ----------
wb = Workbook()
wb.remove(wb.active)
att1_rows = []
for r in records:
    att1_rows.append([r["cid"], r["gid"], r["ch"], CCODE[r["ch"]], r["ctype"], r["theme"],
                      r["seg"], r["sku"], fmt_dt(r["pub"]), r["imp"], r["likes"],
                      r["comments"], r["shares"], r["clicks"], r["orders"],
                      "" if r["gmv"] is None else r["gmv"]])
write_table(wb, "内容表现",
            "附件01 跨渠道内容表现数据（2025-10-01~12-31）",
            ["内容ID", "内容组ID", "渠道", "渠道code", "内容类型", "主题", "目标人群段",
             "关联SKU", "发布时间", "曝光", "点赞", "评论", "分享", "点击", "归因订单", "GMV_元"],
            att1_rows,
            [10, 11, 9, 9, 11, 14, 11, 11, 12, 10, 9, 8, 8, 9, 9, 10],
            notes=["互动=(点赞+评论+分享)；GMV_元为人民币元；目标人群段为内容投放目标标签；"
                   "同一内容组ID为同一创意的跨渠道分发；分析时须先按附件05口径完成清洗。"])
save_wb(wb, os.path.join(ATT, "附件01_跨渠道内容表现数据.xlsx"))

# ---------- 附件02 受众画像 ----------
wb = Workbook()
wb.remove(wb.active)
write_table(wb, "受众画像",
            "附件02 受众画像基数（渠道×人群段，2025-12月度快照）",
            ["渠道", "渠道code", "人群段", "粉丝数", "月触达人数", "月成交买家数"],
            [[a["ch"], CCODE[a["ch"]], a["seg"], a["fans"], a["reach"], a["buyers"]]
             for a in audience],
            [10, 10, 12, 12, 13, 13],
            notes=["粉丝数/触达/买家为2025-12月度快照；用于判断各人群段在渠道内的规模权重背景，"
                   "不参与偏好指数计算。"])
save_wb(wb, os.path.join(ATT, "附件02_受众画像数据.xlsx"))

# ---------- 附件03 候选选题池 ----------
wb = Workbook()
wb.remove(wb.active)
write_table(wb, "候选选题池",
            "附件03 2026年1-2月候选选题池（30条，年货节+春节档）",
            ["选题编号", "选题方向", "内容类型", "目标人群段", "关联品类", "预估制作成本元", "建议渠道"],
            [[t["tid"], t["desc"], t["ctype"], t["seg"], t["cat"], t["cost"], t["chans"]]
             for t in TOPIC_POOL],
            [10, 30, 11, 11, 10, 14, 14],
            notes=["选题方向为候选创意描述；内容类型∈6类；目标人群段∈5段；建议渠道1~2个（+号分隔）；"
                   "成本为单条制作预估元。"])
save_wb(wb, os.path.join(ATT, "附件03_候选选题池.xlsx"))

# ---------- 附件04 分析口径与阈值 ----------
wb = Workbook()
wb.remove(wb.active)
write_table(wb, "分析口径",
            "附件04 分析口径与阈值（PA-001~009）",
            ["规则编号", "规则名称", "规则内容", "参数/阈值"],
            [
                ["PA-001", "指标定义", "互动率=(点赞+评论+分享)/曝光；CTR=点击/曝光；CVR=归因订单/点击；千次曝光订单=归因订单/曝光×1000；千次曝光GMV=GMV_元/曝光×1000（GMV缺失按0计）", "分母均为曝光或点击"],
                ["PA-002", "数据清洗与剔除", "①同一内容ID同渠道多条记录去重，保留曝光最高者（去重键=内容ID+渠道；同内容组同渠道的不同内容ID属正常多篇投放不得去重）②目标人群段为空或“未标注”剔除③单条曝光<2000剔除", "曝光下限2000"],
                ["PA-003", "分组维度", "人群段×渠道交叉矩阵(5×4=20格)、人群段×内容类型矩阵(5×6=30格)、主题大类×人群段矩阵、渠道×内容类型基准、同内容组跨渠道对比", "5组"],
                ["PA-004", "互动偏好指数", "PI_er=组互动率/基准互动率；基准口径：人群段×渠道矩阵用渠道内基准(该渠道全部有效记录)，其余矩阵用全人群有效样本基准；PI≥1.15偏好高、≤0.85偏好低、其余中性", "阈值1.15/0.85"],
                ["PA-005", "转化偏好指数", "PI_ord=组千次曝光订单/基准千次曝光订单；基准口径同PA-004；同阈值判定", "阈值1.15/0.85"],
                ["PA-006", "显著性判定", "双比例z检验α=0.05双侧(|z|≥1.96显著)；人群段×渠道矩阵检验组指标vs该渠道全部有效记录基准，其余矩阵检验组指标vs全人群全部有效记录基准（基准均含本组合）；偏好高=PI≥1.15且z≥1.96，偏好低=PI≤0.85且z≤-1.96，否则中性", "z临界1.96"],
                ["PA-007", "样本量门槛与跨渠道对比", "组合样本数(有效内容条数)<5标“样本不足”不评级；同内容组跨渠道对比仅纳入≥2个渠道均有有效记录的内容组；组内转化最优渠道=千次曝光订单最高者、互动最优渠道=互动率最高者，并列时先比另一指标再按渠道序小红书>抖音>视频号>公众号；渠道独有内容=有效记录仅分布于单一渠道的内容组", "n≥5"],
                ["PA-008", "渠道内偏好校正", "渠道内PI=组指标/该渠道基准指标（互动率、千次曝光订单各一），用于区分“渠道整体表现强”与“该人群在该渠道相对偏好高”，是口径复核的核心依据", "校正基准=渠道基准"],
                ["PA-009", "选题推荐", "对每个人群段：①互动Top2渠道=该段渠道格(n≥5)按渠道内互动PI_er降序Top2；②转化Top2渠道=按渠道内转化PI_ord降序Top2；③互动Top2内容类型=该段类型格(n≥5)按互动PI_er(全人群基准)降序Top2；④选题池筛目标人群段=该段且建议渠道与①∪②交集非空者，其中内容类型∈③者优先，再按成本升序取Top5，不足5条全取", "Top2/Top5"],
            ],
            [12, 20, 95, 30],
            notes=["全部指标与判定必须可由附件01~03按本口径独立复算；千次曝光GMV仅作商业参考不参与偏好判定（受SKU价格结构影响）；"
                   "人群段×渠道矩阵采用渠道内基准剔除渠道主效应，是本题偏好判定的关键口径。"])
# 主题大类映射
write_table(wb, "主题大类映射",
            "附件04 主题→主题大类映射（20主题→10大类）",
            ["主题", "主题大类"],
            [[t, TOPIC_GROUP[t]] for t in THEME_NAMES],
            [20, 14],
            notes=["主题大类是PA-003第三组矩阵的分组键；映射为固定口径。"], freeze=3)
# 渠道内容类型适配
write_table(wb, "渠道类型适配",
            "附件04 渠道×内容类型适配（投放可行性口径）",
            ["渠道", "可投放内容类型"],
            [[ch, "、".join(CHAN_TYPE_W[ch])] for ch in CHANNELS],
            [10, 60],
            notes=["同一内容组跨渠道分发时各渠道形式可不同（如同一创意在抖音为短视频、在公众号为图文长文）；"
                   "该表为各渠道实际投放类型集合，供同内容跨渠道对比时核对形式适配。"], freeze=3)
save_wb(wb, os.path.join(ATT, "附件04_分析口径与阈值.xlsx"))

# ---------- 附件05 口径复核清单 ----------
wb = Workbook()
wb.remove(wb.active)
write_table(wb, "口径复核清单",
            "附件05 数据口径复核清单（R1~R8）",
            ["复核编号", "类型", "问题描述", "处置要求/口径说明"],
            [
                ["R1", "数据处理", "附件01存在同一内容ID在同渠道的重复记录（重复抓取/重复发布）", "按PA-002①去重：同内容ID同渠道保留曝光最高者，其余剔除；去重键=内容ID+渠道，同内容组同渠道的不同内容ID属正常多篇投放不得去重"],
                ["R2", "数据处理", "部分记录目标人群段为空或标注“未标注”", "按PA-002②剔除：无法归入五个人群段的记录不参与任何分群与基准计算"],
                ["R3", "数据处理", "存在单条曝光偏低的记录", "按PA-002③剔除：单条曝光<2000不参与任何分群比较"],
                ["R4", "口径提示", "个别记录归因订单大于点击量", "归因订单含跨期归因与直播切片挂车归因，个别订单>点击属正常口径；按原值保留，不得修改，并在口径说明中标注记录数"],
                ["R5", "口径提示", "部分记录GMV_元为空", "千次曝光GMV分子按0计（PA-001）；千次曝光GMV仅作商业参考不参与偏好判定"],
                ["R6", "口径提示", "渠道曝光口径不一致：公众号“曝光”为图文阅读+在看口径、视频号含直播回放进入、小红书/抖音为内容曝光", "跨渠道绝对值比较须谨慎；同内容组跨渠道对比结论用于方向性判断，正式结论以渠道内偏好校正（PA-008）为准"],
                ["R7", "口径提示", "同主题内容可能分属不同内容组ID", "同内容归并以内容组ID为准，同主题不同组不视为同内容；渠道独有内容按有效记录仅分布于单一渠道的组认定（PA-007）"],
                ["R8", "口径提示", "附件02受众画像为2025-12月度快照", "仅作各人群段在渠道内规模权重背景参考，不参与偏好指数与显著性计算；内容分群规模以附件01有效样本为准"],
            ],
            [10, 10, 50, 85],
            notes=["R1~R3为必须执行的数据处理项；R4~R8为口径提示项，分析报告须在口径说明中逐项回应。"])
save_wb(wb, os.path.join(ATT, "附件05_口径复核清单.xlsx"))

# ============================================================
# 6. 交付物
# ============================================================
wb = Workbook()
wb.remove(wb.active)

# Sheet1 人群段×渠道矩阵
rows_a = []
for seg in SEGMENTS:
    for ch in CHANNELS:
        d = matrix_a[(seg, ch)]
        au = audience_map[(ch, seg)]
        rows_a.append([seg, ch, au["reach"], d["n"], d["imp"], d["inter"],
                       round(d["er"], 4), round(d["pi_er_g"], 3), round(d["pi_er_c"], 3),
                       round(d["z_er"], 2), d["r_er"], d["ord"], round(d["o1000"], 3),
                       round(d["pi_ord_g"], 3), round(d["pi_ord_c"], 3), round(d["z_ord"], 2),
                       d["r_ord"], round(d["gmv1000"], 2)])
write_table(wb, "人群段×渠道矩阵",
            "人群段×渠道交叉偏好矩阵（有效样本，判定基准=渠道内PI+渠道基准z检验）",
            ["人群段", "渠道", "月触达人数", "样本数", "总曝光", "总互动", "互动率",
             "互动PI(全)", "渠道内互动PI", "互动z", "互动判定",
             "总订单", "千次曝光订单", "转化PI(全)", "渠道内转化PI", "转化z", "转化判定", "千次曝光GMV"],
            rows_a,
            [11, 8, 11, 8, 11, 10, 9, 10, 12, 8, 9, 9, 12, 10, 12, 8, 9, 11],
            notes=["互动PI(全)=组互动率/全人群基准("
                   + f"{TOT_ER:.4f}" + ")；渠道内互动PI=组互动率/该渠道基准；判定=渠道内PI阈值1.15/0.85"
                   + "且z检验(vs该渠道基准)显著(|z|≥1.96)；样本数<5标样本不足。"
                   + "月触达人数取自附件02，仅作规模背景。"],
            freeze=4)

# Sheet2 人群段×内容类型矩阵
hdr_b = ["人群段", "内容类型", "样本数", "总曝光", "总互动", "互动率", "互动PI", "互动z", "互动判定",
         "总订单", "千次曝光订单", "转化PI", "转化z", "转化判定", "千次曝光GMV"]
rows_b = []
for seg in SEGMENTS:
    for ct in CTYPES:
        d = matrix_b.get((seg, ct))
        if not d:
            rows_b.append([seg, ct, 0, 0, 0, 0, 0, 0, "样本不足", 0, 0, 0, 0, "样本不足", 0])
            continue
        rows_b.append([seg, ct, d["n"], d["imp"], d["inter"], round(d["er"], 4),
                       round(d["pi_er"], 3), round(d["z_er"], 2), d["r_er"],
                       d["ord"], round(d["o1000"], 3), round(d["pi_ord"], 3),
                       round(d["z_ord"], 2), d["r_ord"], round(d["gmv1000"], 2)])
write_table(wb, "人群段×内容类型矩阵",
            "人群段×内容类型偏好矩阵（有效样本，基准=全人群）",
            hdr_b, rows_b,
            [11, 11, 8, 11, 10, 9, 9, 8, 9, 9, 12, 9, 8, 9, 11],
            notes=["互动PI=组互动率/全人群基准("
                   + f"{TOT_ER:.4f}" + ")；转化PI=组千次曝光订单/全人群("
                   + f"{TOT_O1000:.3f}" + ")；判定=PI阈值1.15/0.85且z显著(vs全人群基准)；"
                   + "样本数<5标样本不足；千次曝光GMV仅作商业参考。"],
            freeze=4)

# Sheet3 主题大类×人群段矩阵
rows_c = []
for seg in SEGMENTS:
    for tg in sorted(set(TOPIC_GROUP.values())):
        d = matrix_c.get((seg, tg))
        if not d:
            continue
        rows_c.append([seg, tg, d["n"], d["imp"], d["ord"], round(d["o1000"], 3),
                       round(d["pi_ord"], 3), round(d["z_ord"], 2), d["r_ord"],
                       round(d["gmv1000"], 2)])
write_table(wb, "主题大类×人群段矩阵",
            "主题大类×人群段转化偏好矩阵（有效样本，基准=全人群）",
            ["人群段", "主题大类", "样本数", "总曝光", "总订单", "千次曝光订单",
             "转化PI", "转化z", "转化判定", "千次曝光GMV"],
            rows_c,
            [11, 12, 8, 11, 9, 12, 9, 8, 9, 11],
            notes=["主题大类映射见附件04“主题大类映射”表；转化PI=组千次曝光订单/全人群("
                   + f"{TOT_O1000:.3f}" + ")；判定=PI阈值1.15/0.85且z显著；样本数<5标样本不足；"
                   + "千次曝光GMV仅作商业参考。"],
            freeze=4)

# Sheet4 同内容跨渠道对比（明细+适配统计两块）
ws = wb.create_sheet("同内容跨渠道对比")
write_title(ws, "同内容组跨渠道表现对比与渠道适配统计（有效样本）", 12)
notes_row = 2
note_cell = ws.cell(row=notes_row, column=1,
                    value="跨渠道对比仅纳入≥2渠道均有有效记录的内容组；组内转化最优=千次曝光订单最高、互动最优=互动率最高"
                          "（并列按PA-007规则）；渠道独有内容=有效记录仅单渠道的组。")
note_cell.alignment = WRAP
ws.merge_cells(start_row=notes_row, start_column=1, end_row=notes_row, end_column=12)
hdr4 = ["内容组ID", "主题", "主题大类", "人群段", "渠道", "内容类型", "样本数",
        "总曝光", "互动率", "千次曝光订单", "组内判定", "最优标记"]
hr = 4
for c, h in enumerate(hdr4, 1):
    ws.cell(row=hr, column=c, value=h)
style_header(ws, hr, len(hdr4))
rr = hr + 1
n_detail = 0
for gid in sorted(multi_groups, key=lambda g: (multi_groups[g]["tgroup"], g)):
    d = multi_groups[gid]
    for ch in sorted(d["per"], key=CHAN_ORDER.index):
        cell = d["per"][ch]
        rank = []
        if d["best_ord"] == ch:
            rank.append("转化最优")
        if d["best_er"] == ch:
            rank.append("互动最优")
        ws.cell(row=rr, column=1, value=gid)
        ws.cell(row=rr, column=2, value=d["theme"])
        ws.cell(row=rr, column=3, value=d["tgroup"])
        ws.cell(row=rr, column=4, value=d["seg"])
        ws.cell(row=rr, column=5, value=ch)
        ws.cell(row=rr, column=6, value="、".join(cell["types"]))
        ws.cell(row=rr, column=7, value=cell["n"])
        ws.cell(row=rr, column=8, value=cell["imp"])
        ws.cell(row=rr, column=9, value=round(cell["er"], 4))
        ws.cell(row=rr, column=10, value=round(cell["o1000"], 3))
        ws.cell(row=rr, column=11, value="、".join(rank) if rank else "—")
        # 第12列预留给渠道列头对齐（组内判定已在11列）
        rr += 1
        n_detail += 1
# 适配统计块
gap = rr + 2
ws.cell(row=gap, column=1, value="主题大类×渠道最优统计（跨渠道组数=" + str(len(multi_groups)) + "）").font = Font(bold=True, size=12)
hr2 = gap + 2
hdr_ad = ["主题大类", "跨渠道组数",
          "转化最优-小红书", "转化最优-抖音", "转化最优-视频号", "转化最优-公众号",
          "互动最优-小红书", "互动最优-抖音", "互动最优-视频号", "互动最优-公众号"]
for c, h in enumerate(hdr_ad, 1):
    ws.cell(row=hr2, column=c, value=h)
style_header(ws, hr2, len(hdr_ad))
rr2 = hr2 + 1
for row in adapt_rows:
    ws.cell(row=rr2, column=1, value=row["tgroup"])
    ws.cell(row=rr2, column=2, value=row["n_groups"])
    for i, ch in enumerate(CHANNELS):
        ws.cell(row=rr2, column=3 + i, value=row[f"best_ord_{ch}"])
        ws.cell(row=rr2, column=7 + i, value=row[f"best_er_{ch}"])
    rr2 += 1
# 汇总行
tot_ord_cnt = defaultdict(int)
tot_er_cnt = defaultdict(int)
for d in multi_groups.values():
    tot_ord_cnt[d["best_ord"]] += 1
    tot_er_cnt[d["best_er"]] += 1
ws.cell(row=rr2, column=1, value="全部跨渠道组")
for i, ch in enumerate(CHANNELS):
    ws.cell(row=rr2, column=3 + i, value=tot_ord_cnt.get(ch, 0))
    ws.cell(row=rr2, column=7 + i, value=tot_er_cnt.get(ch, 0))
ws.cell(row=rr2, column=2, value=len(multi_groups))
rr2 += 2
ws.cell(row=rr2, column=1,
        value="渠道独有内容表现：" + "；".join(
            f"{ch}独有组{exclusive[ch]['groups']}个/有效记录{exclusive[ch]['a']['n']}条/"
            f"互动率{exclusive[ch]['m']['er']:.4f}/千次曝光订单{exclusive[ch]['m']['o1000']:.3f}"
            for ch in CHANNELS))
autowidth(ws, [10, 16, 10, 10, 9, 13, 9, 10, 9, 12, 14, 9])
wrap_all(ws, 3)
ws.freeze_panes = "A5"

# Sheet5 渠道×内容类型基准
rows_d = []
for (ch, ct), d in sorted(matrix_d.items(), key=lambda x: (CHAN_ORDER.index(x[0][0]), x[0][1])):
    rows_d.append([ch, ct, d["n"], d["imp"], d["inter"], round(d["er"], 4),
                   d["ord"], round(d["o1000"], 3), round(d["gmv1000"], 2)])
write_table(wb, "渠道×内容类型基准",
            "渠道×内容类型表现基准（有效样本，样本数≥5）",
            ["渠道", "内容类型", "样本数", "总曝光", "总互动", "互动率",
             "总订单", "千次曝光订单", "千次曝光GMV"],
            rows_d,
            [9, 11, 8, 11, 10, 9, 9, 12, 11],
            notes=["平均互动率=总互动/总曝光；千次曝光订单=总订单/总曝光×1000；"
                   "千次曝光GMV=总GMV/总曝光×1000（GMV缺失按0计）。"],
            freeze=4)

# Sheet6 渠道独有内容表现
rows_e = []
for ch in CHANNELS:
    e = exclusive[ch]
    m = e["m"]
    rows_e.append([ch, e["groups"], e["a"]["n"], e["a"]["imp"], e["a"]["inter"],
                   round(m["er"], 4), e["a"]["orders"], round(m["o1000"], 3),
                   round(m["gmv1000"], 2)])
write_table(wb, "渠道独有内容表现",
            "渠道独有内容表现（有效记录仅分布于单一渠道的内容组）",
            ["渠道", "独有内容组数", "有效记录数", "总曝光", "总互动", "互动率",
             "总订单", "千次曝光订单", "千次曝光GMV"],
            rows_e,
            [9, 14, 12, 11, 10, 9, 9, 12, 11],
            notes=["渠道独有内容=该组有效记录全部分布于本渠道（PA-007）；"
                   "独有内容结构与跨渠道组不同，渠道间绝对值比较须结合内容类型结构解读（见口径说明）。"],
            freeze=4)

# Sheet7 偏好结论与选题推荐
rows_f = []
for seg in SEGMENTS:
    rec = recommendations[seg]
    matched_str = "；".join(
        f"{t['tid']}:{t['desc']}({t['ctype']}/{t['chans']}/¥{t['cost']})" for t in rec["matched"]) or "无命中"
    rows_f.append([seg, "、".join(rec["top_ch_er"]), "、".join(rec["top_ch_ord"]),
                   "、".join(rec["top_types"]), rec["pool_n"], rec["matched_n"], matched_str])
write_table(wb, "偏好结论与选题推荐",
            "五人群段偏好结论与2026年1-2月选题推荐（PA-009）",
            ["人群段", "互动Top2渠道(渠道内PI)", "转化Top2渠道(渠道内PI)", "互动Top2内容类型",
             "选题池候选数", "渠道命中数", "推荐选题(编号:方向/类型/建议渠道/成本)"],
            rows_f,
            [11, 22, 22, 18, 11, 11, 100],
            notes=["互动/转化Top2渠道按渠道内PI降序（样本数≥5）；互动Top2内容类型按全人群基准互动PI降序；"
                   "推荐选题=该人群段选题池中建议渠道命中Top2渠道集合者，内容类型命中互动Top2者优先，"
                   "再按成本升序取Top5。"],
            freeze=4)

# Sheet8 口径说明与复核
rows_g = [
    ["分析窗口", "2025-10-01~12-31内容表现记录；有效样本=经PA-002清洗后共" + str(len(valid)) + "条"],
    ["清洗漏斗", f"原始{S['raw']}条 → 去重剔除{S['dedup_removed']}条(R1) → 人群段标签剔除{S['label_removed']}条(R2) → 低曝光剔除{S['low_removed']}条(PA-002③) → 有效{len(valid)}条"],
    ["指标口径", "互动率=(赞+评+享)/曝光；CTR=点击/曝光；CVR=归因订单/点击；千次曝光订单=订单/曝光×1000；千次曝光GMV=GMV_元/曝光×1000(GMV缺失按0计)"],
    ["偏好指数", "PI_er=组互动率/基准互动率；PI_ord=组千次曝光订单/基准千次曝光订单；人群段×渠道矩阵基准=渠道内基准，其余矩阵基准=全人群基准"],
    ["显著性判定", "双比例z检验α=0.05双侧(|z|≥1.96)；人群段×渠道矩阵检验vs渠道基准，其余矩阵检验vs全人群基准；偏好高=PI≥1.15且z≥1.96，偏好低=PI≤0.85且z≤-1.96，否则中性"],
    ["样本门槛", "组合样本数<5标“样本不足”不评级"],
    ["跨渠道对比口径", f"纳入≥2渠道有效记录的内容组共{len(multi_groups)}个；渠道独有内容组见Sheet6"],
    ["渠道内偏好校正", "渠道内PI=组指标/该渠道基准，用于区分渠道整体强弱与人群相对偏好（PA-008）"],
    ["选题推荐规则", "PA-009：互动/转化Top2渠道(渠道内PI)+互动Top2内容类型+选题池渠道命中+类型优先+成本升序Top5"],
    ["R1~R8复核结论", "R1去重4条、R2标签剔除6条、R3低曝光剔除按PA-002；R4归因订单>点击记录"
     + str(len(abn_cids)) + "条按原值保留；R5 GMV缺失" + str(len(gmv_missing_cids)) +
     "条千次曝光GMV按0计；R6渠道曝光口径差异已在跨渠道对比中作方向性解读；"
     "R7同内容归并以内容组ID为准；R8受众画像仅作规模背景不参与计算"],
    ["分母声明", "所有比率分母已在指标定义中标注（曝光或点击）；千次曝光类分母为曝光×1000"],
]
write_table(wb, "口径说明与复核",
            "分析口径说明与R1~R8复核结论",
            ["项目", "说明"],
            rows_g,
            [18, 120],
            notes=["所有数字可由附件01~05按PA-001~009独立复算。"],
            freeze=3)

save_wb(wb, os.path.join(DEL, "棉朵BloomBaby跨渠道受众偏好差异分析报告.xlsx"))

# ============================================================
# 7. stats.json
# ============================================================
stats = {
    "window": "2025-10-01~2025-12-31",
    "raw_records": S["raw"],
    "dedup_removed": S["dedup_removed"],
    "label_removed": S["label_removed"],
    "low_removed": S["low_removed"],
    "valid_records": len(valid),
    "multi_channel_groups": len(multi_groups),
    "multi_channel_group_records": sum(len(d["per"]) for d in multi_groups.values()),
    "exclusive_groups_total": sum(e["groups"] for e in exclusive.values()),
    "baselines": {"er": round(TOT_ER, 4), "o1000": round(TOT_O1000, 3),
                  "ord_rate": round(TOT_ORD_RATE, 6)},
    "channel_baselines": {ch: {"n": chan_rows[ch]["a"]["n"], "imp": chan_rows[ch]["a"]["imp"],
                               "er": round(chan_rows[ch]["m"]["er"], 4),
                               "o1000": round(chan_rows[ch]["m"]["o1000"], 3)}
                         for ch in CHANNELS},
    "matrix_a": {f"{seg}|{ch}": {k: (round(v, 4) if isinstance(v, float) else v)
                                 for k, v in matrix_a[(seg, ch)].items()}
                 for seg in SEGMENTS for ch in CHANNELS},
    "matrix_a_counts": {
        "er": {r: sum(1 for seg in SEGMENTS for ch in CHANNELS
                      if matrix_a[(seg, ch)]["r_er"] == r)
               for r in ["偏好高", "偏好低", "中性", "样本不足"]},
        "ord": {r: sum(1 for seg in SEGMENTS for ch in CHANNELS
                       if matrix_a[(seg, ch)]["r_ord"] == r)
                for r in ["偏好高", "偏好低", "中性", "样本不足"]},
    },
    "matrix_b_cells": len(matrix_b),
    "matrix_c_cells": len(matrix_c),
    "matrix_d_cells": len(matrix_d),
    "adapt_stats": adapt_rows,
    "channel_winners": {
        "ord": {ch: tot_ord_cnt.get(ch, 0) for ch in CHANNELS},
        "er": {ch: tot_er_cnt.get(ch, 0) for ch in CHANNELS},
    },
    "exclusive": {ch: {"groups": exclusive[ch]["groups"], "n": exclusive[ch]["a"]["n"],
                       "er": round(exclusive[ch]["m"]["er"], 4),
                       "o1000": round(exclusive[ch]["m"]["o1000"], 3)}
                 for ch in CHANNELS},
    "recommendations": {seg: {"top_ch_er": recommendations[seg]["top_ch_er"],
                              "top_ch_ord": recommendations[seg]["top_ch_ord"],
                              "top_types": recommendations[seg]["top_types"],
                              "pool_n": recommendations[seg]["pool_n"],
                              "matched": [t["tid"] for t in recommendations[seg]["matched"]],
                              "matched_n": recommendations[seg]["matched_n"]}
                        for seg in SEGMENTS},
    "quality": {"dup_pairs": len(dup_removed_meta), "label_missing": len(label_missing_cids),
                "orders_gt_clicks": len(abn_cids), "gmv_missing": len(gmv_missing_cids)},
}
with open(os.path.join(TMP, "stats.json"), "w") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"raw={S['raw']} valid={len(valid)} multi_groups={len(multi_groups)} "
      f"dedup={S['dedup_removed']} label={S['label_removed']} low={S['low_removed']}")
print(f"TOT_ER={TOT_ER:.4f} TOT_O1000={TOT_O1000:.3f}")
print("channel winners ord:", dict(tot_ord_cnt), "er:", dict(tot_er_cnt))
for seg in SEGMENTS:
    rec = recommendations[seg]
    print(seg, "| er_top:", rec["top_ch_er"], "ord_top:", rec["top_ch_ord"],
          "types:", rec["top_types"], "pool:", rec["pool_n"], "hit:", rec["matched_n"],
          [t["tid"] for t in rec["matched"]])
print("matrix_a er ratings:", stats["matrix_a_counts"]["er"])
print("matrix_a ord ratings:", stats["matrix_a_counts"]["ord"])
