#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037520256814884 客户分层与画像工作流 > 计算客户生命周期价值（P1，meta_hit=true）
场景：棉朵BloomBaby母婴生命周期CLV建模。孕期→新生儿→婴幼→学龄前阶段进阶，
品类×月龄段迁移率矩阵建模分月龄段预测净贡献，阶段流失率修正（到达概率连乘），
家庭多孩系数与判例，客户级订单聚合（历史净贡献）+ CLV报告输出。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
"""
import json
import os
import random
import sys
from collections import Counter
from datetime import date, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037520256814884"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASELINE = date(2025, 11, 1)
WINDOW = "2024-11~2025-10"
REPORT_NAME = "棉朵BloomBaby母婴生命周期CLV核算报告.xlsx"
RND = random.Random(20251101)

# ---------- 模型口径常量（与附件04/05一致） ----------
# 月龄段定义：(seg_id, 阶段, 月龄下界, 月龄上界) 含端点；孕期月龄为负（距预产期月数）
SEGMENTS = [
    ("S01", "孕期", -9, -7),
    ("S02", "孕期", -6, -4),
    ("S03", "孕期", -3, -1),
    ("S04", "新生儿", 0, 2),
    ("S05", "新生儿", 3, 6),
    ("S06", "婴幼", 7, 12),
    ("S07", "婴幼", 13, 18),
    ("S08", "婴幼", 19, 24),
    ("S09", "学龄前", 25, 36),
    ("S10", "学龄前", 37, 48),
    ("S11", "学龄前", 49, 60),
]
STAGES = ["孕期", "新生儿", "婴幼", "学龄前"]
STAGE_IDX = {s: i for i, s in enumerate(STAGES)}
# 阶段迁移流失率：阶段A→阶段B进阶时流失比例
TRANSITIONS = [("孕期", "新生儿", 0.15), ("新生儿", "婴幼", 0.22), ("婴幼", "学龄前", 0.18)]
CATS = ["奶粉", "纸尿裤", "辅食", "洗护", "玩具", "出行装备", "孕产妇用品"]
# 品类经营口径：月均GMV(购买月,元) / 贡献率 / 退款率
CAT_ECON = {
    "奶粉": (860, 0.16, 0.012),
    "纸尿裤": (420, 0.18, 0.008),
    "辅食": (260, 0.20, 0.010),
    "洗护": (150, 0.26, 0.015),
    "玩具": (180, 0.30, 0.020),
    "出行装备": (560, 0.22, 0.018),
    "孕产妇用品": (380, 0.24, 0.015),
}
# 品类×月龄段购买渗透率矩阵（当月购买该品类的概率）
PEN = {
    "孕产妇用品": {"S01": 0.70, "S02": 0.55, "S03": 0.45},
    "纸尿裤": {"S03": 0.20, "S04": 0.95, "S05": 0.90, "S06": 0.85, "S07": 0.80, "S08": 0.75, "S09": 0.55, "S10": 0.30, "S11": 0.10},
    "奶粉": {"S03": 0.15, "S04": 0.80, "S05": 0.85, "S06": 0.75, "S07": 0.60, "S08": 0.50, "S09": 0.35, "S10": 0.20, "S11": 0.10},
    "辅食": {"S05": 0.25, "S06": 0.85, "S07": 0.80, "S08": 0.70, "S09": 0.45, "S10": 0.25, "S11": 0.10},
    "洗护": {"S02": 0.10, "S03": 0.30, "S04": 0.55, "S05": 0.60, "S06": 0.65, "S07": 0.60, "S08": 0.55, "S09": 0.50, "S10": 0.45, "S11": 0.40},
    "玩具": {"S04": 0.05, "S05": 0.15, "S06": 0.35, "S07": 0.50, "S08": 0.60, "S09": 0.65, "S10": 0.60, "S11": 0.55},
    "出行装备": {"S03": 0.10, "S04": 0.25, "S05": 0.30, "S06": 0.40, "S07": 0.35, "S08": 0.30, "S09": 0.35, "S10": 0.30, "S11": 0.25},
}
MULTI_CHILD = {1: 1.00, 2: 1.35, 3: 1.60}
# 价值分层阈值（单位元，对CLV=历史净贡献+多孩系数×阶段预测净贡献 分层；与附件05 LC-009一致）
TIERS = [("S", 9000, None), ("A", 5500, 9000), ("B", 3000, 5500), ("C", 0, 3000)]
N_CUST = 120
CHANNELS = {"天猫旗舰店": 30, "私域小程序": 26, "京东自营": 22, "抖音小店": 18, "线下门店": 14, "跨境站点": 10}
# 月龄分布槽位：阶段→(数量, 月龄范围)
AGE_PLAN = {"孕期": (24, -9, -1), "新生儿": (20, 0, 6), "婴幼": (34, 7, 24), "学龄前": (36, 25, 58), "超龄": (6, 61, 66)}


def seg_of_age(age):
    """月龄→月龄段。<-9不入模型(返回None)；>60按末段S11口径（仅用于历史订单归类）。"""
    if age < -9:
        return None
    if age > 60:
        return SEGMENTS[-1]
    for s in SEGMENTS:
        if s[2] <= age <= s[3]:
            return s
    raise ValueError(age)


def stage_of_age(age):
    if age < -9:
        return "未入模型"
    if age > 60:
        return "超龄"
    return seg_of_age(age)[1]


def seg_net(seg_id):
    """月龄段月均预测净贡献=Σ品类 渗透率×品类月均GMV×(1-退款率)×贡献率。"""
    total = 0.0
    for cat in CATS:
        p = PEN[cat].get(seg_id, 0.0)
        gmv, margin, rf = CAT_ECON[cat]
        total += p * gmv * (1 - rf) * margin
    return total


SEG_NET = {s[0]: seg_net(s[0]) for s in SEGMENTS}


def reach(cur_stage, tgt_stage):
    """阶段到达概率：当前阶段=1；未来阶段=连乘(1-各进阶流失率)。"""
    ci, ti = STAGE_IDX[cur_stage], STAGE_IDX[tgt_stage]
    if ti <= ci:
        return 1.0
    r = 1.0
    for a, b, churn in TRANSITIONS:
        ia, ib = STAGE_IDX[a], STAGE_IDX[b]
        if ia >= ci and ib <= ti:
            r *= (1 - churn)
    return r


def predict_parts(age):
    """阶段进阶预测：返回[(seg_id,stage,剩余月数,到达概率,段净贡献,贡献额)]；>60月龄为空。"""
    if age > 60:
        return []
    cur_seg = seg_of_age(age)
    cur_stage = cur_seg[1]
    parts = []
    for seg in SEGMENTS:
        sid, st, lo, hi = seg
        if STAGE_IDX[st] < STAGE_IDX[cur_stage]:
            continue
        if lo <= age <= hi:
            months = hi - age + 1  # 当前段剩余月数含当月
        elif STAGE_IDX[st] == STAGE_IDX[cur_stage]:
            if hi < age:
                continue
            months = hi - lo + 1
        else:
            months = hi - lo + 1
        parts.append((sid, st, months, reach(cur_stage, st), SEG_NET[sid], months * SEG_NET[sid] * reach(cur_stage, st)))
    return parts


def tier_of(clv):
    for name, lo, hi in TIERS:
        if clv >= lo and (hi is None or clv < hi):
            return name
    raise ValueError(clv)


def band_of(days):
    if days <= 30:
        return "活跃"
    if days <= 90:
        return "休眠"
    return "流失"


def seg_for_order(age):
    """订单月龄归段：-12~-9月备孕订单按孕早期S01口径；<-12月不产生订单。"""
    if age < -12:
        return None
    if age < -9:
        return SEGMENTS[0]
    return seg_of_age(age)


def month_diff(d):
    """订单日距基准月2025-11的月数差。"""
    return (BASELINE.year - d.year) * 12 + (BASELINE.month - d.month)


# ---------- 1. 会员主数据 ----------
# 判例工程化会员（先固定，再补随机）
ENGINEER = {
    "CU-003": {"age": -1, "note": "月龄边界：-1月属孕晚期S03，次月入新生儿S04"},
    "CU-004": {"age": 0, "parity": 2, "src": "问卷", "note": "月龄边界：0月属新生儿S04；2孩问卷"},
    "CU-005": {"age": 24, "note": "月龄边界：24月为婴幼S08最后1个月"},
    "CU-006": {"age": 25, "parity": 2, "src": "问卷", "note": "月龄边界：25月入学龄前S09"},
    "CU-007": {"age": 61, "note": "超龄判例：月龄>60预测净贡献=0"},
    "CU-008": {"age": 63, "parity": 2, "src": "问卷", "note": "超龄判例：月龄>60预测净贡献=0"},
    "CU-009": {"pq": 1, "pi": 2, "note": "多孩判例：问卷1孩与地址推断2孩冲突，按LC-008问卷优先采用1孩"},
    "CU-010": {"pq": None, "pi": 2, "note": "多孩判例：问卷未填写，按收货地址推断2孩采用×1.35，置信度中"},
    "CU-011": {"parity": 3, "src": "问卷", "note": "多孩判例：问卷3孩采用×1.60"},
    "CU-012": {"force_last": date(2025, 10, 2), "note": "活跃度边界：最近下单距今恰30天判活跃"},
    "CU-013": {"force_last": date(2025, 10, 1), "note": "活跃度边界：最近下单距今恰31天判休眠"},
    "CU-022": {"cap_last": date(2025, 8, 2), "note": "活跃度边界：最近下单距今91天判流失"},
    "CU-023": {"cap_last": date(2025, 8, 3), "note": "活跃度边界：最近下单距今90天判休眠"},
    "CU-015": {"cap_last": date(2025, 6, 20)},
    "CU-016": {"cap_last": date(2025, 7, 8)},
    "CU-017": {"cap_last": date(2025, 7, 15)},
    "CU-018": {"cap_last": date(2025, 6, 30)},
    "CU-019": {"cap_last": date(2025, 7, 22)},
    "CU-020": {"cap_last": date(2025, 5, 28)},
    "CU-021": {"cap_last": date(2025, 7, 1)},
}

cids = [f"CU-{i:03d}" for i in range(1, N_CUST + 1)]
# 月龄分配
age_pool = {}
for st, (n, lo, hi) in AGE_PLAN.items():
    for _ in range(n):
        age_pool.setdefault(st, []).append(RND.randint(lo, hi))
ages = {}
for cid, e in ENGINEER.items():
    if "age" in e:
        ages[cid] = e["age"]
        st = stage_of_age(e["age"]) if e["age"] <= 60 else "超龄"
        for i, a in enumerate(age_pool[st]):
            if a == e["age"]:
                age_pool[st].pop(i)
                break
        else:
            age_pool[st].pop()
for st, lst in age_pool.items():
    for a in lst:
        cid = next(c for c in cids if c not in ages)
        ages[cid] = a
# 渠道分配
chan_list = []
for ch, n in CHANNELS.items():
    chan_list += [ch] * n
RND.shuffle(chan_list)
channels = dict(zip(cids, chan_list))
# 孩次分配
par_final, par_src, par_q, par_inf = {}, {}, {}, {}
engineered_parity = {c: e for c, e in ENGINEER.items() if "parity" in e or "pq" in e or "pi" in e}
rem = [c for c in cids if c not in engineered_parity]
plist = [1] * (84 - sum(1 for e in engineered_parity.values() if (e.get("parity") or e.get("pq") or e.get("pi") or 1) == 1 or (e.get("pq") == 1)))
# 目标 84×1 / 26×2 / 10×3；工程化占用：CU-009采用1孩
need = {1: 84, 2: 26, 3: 10}
for cid, e in engineered_parity.items():
    q, i = e.get("pq"), e.get("pi")
    adopted = q if q is not None else (i if i is not None else e.get("parity", 1))
    par_final[cid] = adopted
    need[adopted] -= 1
    par_q[cid] = q if q is not None else (e.get("parity") if e.get("src") == "问卷" else None)
    par_inf[cid] = i
    if q is not None and i is not None:
        par_src[cid] = "问卷"
    elif q is not None or (e.get("src") == "问卷" and e.get("parity")):
        par_src[cid] = "问卷"
    elif i is not None:
        par_src[cid] = "收货备注推断"
    else:
        par_src[cid] = "默认"
pool = [1] * need[1] + [2] * need[2] + [3] * need[3]
RND.shuffle(pool)
for cid, p in zip(rem, pool):
    par_final[cid] = p
    par_q[cid] = p if p == 3 or RND.random() < 0.9 else None
    par_inf[cid] = p if (p == 2 and par_q[cid] is None) or (p == 2 and RND.random() < 0.15) else None
    if par_q[cid] is not None:
        par_src[cid] = "问卷"
    elif par_inf[cid] is not None:
        par_src[cid] = "收货备注推断"
    else:
        par_src[cid] = "默认"
for cid in cids:
    par_q.setdefault(cid, None)
    par_inf.setdefault(cid, None)

cust = {}
for cid in cids:
    cust[cid] = {
        "cid": cid, "channel": channels[cid], "age": ages[cid],
        "stage": stage_of_age(ages[cid]), "parity": par_final[cid],
        "src": par_src[cid], "pq": par_q[cid], "pi": par_inf[cid],
        "coeff": MULTI_CHILD[par_final[cid]],
        "factor": RND.uniform(0.55, 1.30),
        "note": ENGINEER.get(cid, {}).get("note", ""),
    }

# ---------- 2. 订单明细 ----------
orders = []
oid = 0
for cid in cids:
    c = cust[cid]
    for mi in range(12):
        y, m = 2024 + (11 + mi - 1) // 12, (11 + mi - 1) % 12 + 1
        mdiff = (BASELINE.year - y) * 12 + (BASELINE.month - m)
        age_then = c["age"] - mdiff
        seg = seg_for_order(age_then)
        if seg is None:
            continue
        for cat in CATS:
            p = PEN[cat].get(seg[0], 0.0) * c["factor"]
            if RND.random() < p:
                gmv = CAT_ECON[cat][0]
                amt = round(max(20.0, gmv * RND.uniform(0.65, 1.40)), 2)
                day = RND.randint(1, 28)
                oid += 1
                sch = c["channel"] if RND.random() < 0.8 else RND.choice(list(CHANNELS))
                orders.append({"oid": f"BB-{oid:04d}", "cid": cid, "date": date(y, m, day),
                               "chan": sch, "cat": cat, "amount": amt, "status": "正常"})
# 工程化最近下单约束
for cid, e in ENGINEER.items():
    if "cap_last" in e:
        orders = [o for o in orders if not (o["cid"] == cid and o["date"] > e["cap_last"])]
        if not any(o["cid"] == cid and o["date"] == e["cap_last"] for o in orders):
            age_then = cust[cid]["age"] - month_diff(e["cap_last"])
            seg = seg_for_order(age_then) or SEGMENTS[-1]
            cat = max(CATS, key=lambda k: PEN[k].get(seg[0], 0))
            oid += 1
            orders.append({"oid": f"BB-{oid:04d}", "cid": cid, "date": e["cap_last"],
                           "chan": cust[cid]["channel"], "cat": cat,
                           "amount": round(CAT_ECON[cat][0] * 0.9, 2), "status": "正常"})
    if "force_last" in e:
        orders = [o for o in orders if not (o["cid"] == cid and o["date"] > e["force_last"])]
        if not any(o["cid"] == cid and o["date"] == e["force_last"] for o in orders):
            age_then = cust[cid]["age"] - month_diff(e["force_last"])
            seg = seg_for_order(age_then) or SEGMENTS[-1]
            cat = max(CATS, key=lambda k: PEN[k].get(seg[0], 0))
            oid += 1
            orders.append({"oid": f"BB-{oid:04d}", "cid": cid, "date": e["force_last"],
                           "chan": cust[cid]["channel"], "cat": cat,
                           "amount": round(CAT_ECON[cat][0] * 1.05, 2), "status": "正常"})
# 兜底：孕早期等覆盖窗口短的会员至少保留1笔订单
for cid in cids:
    if any(o["cid"] == cid for o in orders):
        continue
    e = ENGINEER.get(cid, {})
    cap = e.get("cap_last") or e.get("force_last") or date(2025, 10, 15)
    age_then = cust[cid]["age"] - month_diff(cap)
    seg = seg_for_order(age_then)
    d = cap
    while seg is None:
        d = date(d.year, d.month, 1) + timedelta(days=32)
        age_then = cust[cid]["age"] - month_diff(d)
        seg = seg_for_order(age_then)
    cat = max(CATS, key=lambda k: PEN[k].get(seg[0], 0))
    oid += 1
    orders.append({"oid": f"BB-{oid:04d}", "cid": cid, "date": d,
                   "chan": cust[cid]["channel"], "cat": cat,
                   "amount": round(CAT_ECON[cat][0] * 0.95, 2), "status": "正常"})
orders.sort(key=lambda o: (o["date"], o["oid"]))
for i, o in enumerate(orders, 1):
    o["oid"] = f"BB-{i:04d}"
# 退款单：每品类各取一笔（确定性）
refund_cats = ["奶粉", "纸尿裤", "辅食", "玩具", "出行装备", "洗护"]
seen = set()
n_refund = 0
for o in orders:
    if o["cat"] in refund_cats and o["cat"] not in seen and o["status"] == "正常":
        o["status"] = "已退款"
        seen.add(o["cat"])
        n_refund += 1
assert n_refund == 6, n_refund
refund_ids = [o["oid"] for o in orders if o["status"] == "已退款"]

# ---------- 3. 客户级聚合与CLV ----------
for cid in cids:
    c = cust[cid]
    co = [o for o in orders if o["cid"] == cid]
    c["n_orders"] = len(co)
    c["n_valid"] = sum(1 for o in co if o["status"] == "正常")
    c["n_refund"] = sum(1 for o in co if o["status"] == "已退款")
    c["hist_gmv"] = round(sum(o["amount"] for o in co if o["status"] == "正常"), 2)
    c["hist_net"] = round(sum(o["amount"] * (1 - CAT_ECON[o["cat"]][2]) * CAT_ECON[o["cat"]][1]
                              for o in co if o["status"] == "正常"), 2)
    last = max(o["date"] for o in co)
    c["last_order"] = last
    c["days_since"] = (BASELINE - last).days
    c["band"] = band_of(c["days_since"])
    parts = predict_parts(c["age"])
    c["pred_parts"] = parts
    c["pred_raw"] = sum(p[5] for p in parts)
    c["pred_adj"] = c["pred_raw"] * c["coeff"]
    c["cur_seg"] = seg_of_age(c["age"])[0] if c["age"] <= 60 else "超龄"
    c["cur_rem"] = next((p[2] for p in parts if p[0] == c["cur_seg"]), 0)
    c["clv"] = round(c["hist_net"] + c["pred_adj"], 2)
    c["tier"] = tier_of(c["clv"])
    c["first_order"] = min(o["date"] for o in co)
    reg = c["first_order"] - timedelta(days=int(RND.uniform(10, 120)))
    c["reg_date"] = max(reg, date(2024, 1, 1))

clv_list = sorted(cids, key=lambda c: -cust[c]["clv"])
tier_counts = Counter(cust[c]["tier"] for c in cids)
stage_counts = Counter(cust[c]["stage"] for c in cids)
band_counts = Counter(cust[c]["band"] for c in cids)
total_clv = round(sum(cust[c]["clv"] for c in cids), 2)
total_hist = round(sum(cust[c]["hist_net"] for c in cids), 2)
total_pred = round(sum(cust[c]["pred_adj"] for c in cids), 2)
tier_clv = {t: round(sum(cust[c]["clv"] for c in cids if cust[c]["tier"] == t), 2) for t in "SABC"}

chan_agg = {}
for ch in CHANNELS:
    members = [c for c in cids if cust[c]["channel"] == ch]
    chan_agg[ch] = {
        "n": len(members),
        "stages": dict(Counter(cust[c]["stage"] for c in members)),
        "clv_sum": round(sum(cust[c]["clv"] for c in members), 2),
        "clv_avg": round(sum(cust[c]["clv"] for c in members) / len(members), 2),
        "hist_avg": round(sum(cust[c]["hist_net"] for c in members) / len(members), 2),
        "pred_avg": round(sum(cust[c]["pred_adj"] for c in members) / len(members), 2),
        "parity_avg": round(sum(cust[c]["parity"] for c in members) / len(members), 2),
    }

stage_seg_case = {  # 判例佐证
    "boundary_-1": "CU-003", "boundary_0": "CU-004", "boundary_24": "CU-005", "boundary_25": "CU-006",
    "overage_61": "CU-007", "overage_63": "CU-008", "parity_conflict": "CU-009",
    "parity_inferred": "CU-010", "parity_3": "CU-011",
    "act_30": "CU-012", "act_31": "CU-013", "lost_91": "CU-022", "dorm_90": "CU-023",
}

# ---------- xlsx 助手 ----------
def write_table(wb, sheet_name, title, headers, rows, widths):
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
    return ws


def save_wb(wb, path):
    wb.save(path)


# ---------- 4. 附件01 会员主数据 ----------
wb = openpyxl.Workbook()
headers = ["客户ID", "注册渠道", "注册日期", "宝宝月龄@2025-11-01", "当前阶段", "问卷孩次", "地址推断孩次", "采用孩次", "孩次来源", "判例备注"]
rows = []
for cid in cids:
    c = cust[cid]
    rows.append([cid, c["channel"], c["reg_date"].isoformat(), c["age"], c["stage"],
                 c["pq"] if c["pq"] is not None else "未填写",
                 c["pi"] if c["pi"] is not None else "—",
                 c["parity"], c["src"], c["note"] or ""])
write_table(wb, "会员主数据", f"{BRAND}母婴生命周期CLV｜附件01 会员主数据（基准日2025-11-01，共{N_CUST}户）",
            headers, rows, [10, 14, 12, 16, 10, 10, 14, 10, 14, 66])
write_table(wb, "字段字典", "附件01字段字典与口径", ["字段", "口径"], [
    ["宝宝月龄", "基准日2025-11-01的宝宝月龄，整数；孕期为负值=距预产期月数（-3表示3个月后分娩）；>60为超龄。"],
    ["当前阶段", "按LC-004由月龄导出：孕期-9~-1、新生儿0~6、婴幼7~24、学龄前25~60、超龄>60；本列为便利列，判定以月龄为准。"],
    ["问卷孩次", "会员问卷填写的家庭孩子数；未填写为'未填写'。"],
    ["地址推断孩次", "由收货地址备注/订单品类跨度推断的孩次；无推断证据为'—'。"],
    ["采用孩次", "按LC-008优先级采用：问卷>地址推断>默认1孩；冲突以问卷为准。"],
    ["孩次来源", "采用孩次的证据来源：问卷/收货备注推断/默认。"],
    ["判例备注", "需要评审注意的边界或冲突案例说明。"],
], [16, 100])
save_wb(wb, os.path.join(ATT, "附件01_会员主数据.xlsx"))

# ---------- 5. 附件02 订单明细 ----------
wb = openpyxl.Workbook()
headers = ["订单号", "客户ID", "下单日期", "下单渠道", "品类", "订单金额(元)", "订单状态"]
rows = [[o["oid"], o["cid"], o["date"].isoformat(), o["chan"], o["cat"], o["amount"], o["status"]] for o in orders]
write_table(wb, "订单明细", f"{BRAND}母婴生命周期CLV｜附件02 客户订单明细（{WINDOW}，{len(orders)}笔）",
            headers, rows, [12, 10, 12, 14, 12, 14, 10])
write_table(wb, "口径说明", "附件02口径说明", ["项目", "口径"], [
    ["数据范围", f"{WINDOW}全部{len(orders)}笔订单，金额统一人民币元口径。"],
    ["订单状态", "正常/已退款；已退款单按LC-002不计有效GMV与净贡献，但计订单数。"],
    ["下单渠道", "实际下单渠道，可与注册渠道不同；渠道交叉分析按附件01注册渠道。"],
    ["月龄换算", "下单时宝宝月龄=基准日月龄-下单月距2025-11的月数差；-12~-9月为备孕订单按孕早期S01口径归类，<-12月不产生订单；>60月按S11口径归类。"],
    ["退款单清单", "；".join(refund_ids)],
], [16, 104])
save_wb(wb, os.path.join(ATT, "附件02_客户订单明细.xlsx"))

# ---------- 6. 附件03 品类经营口径 ----------
wb = openpyxl.Workbook()
headers = ["品类", "月均GMV(购买月,元)", "贡献率", "退款率", "主要覆盖月龄段", "口径说明"]
seg_span = {cat: ("~".join(s[0] for s in []), "") for cat in CATS}
rows = []
cat_segs = {cat: [s[0] for s in SEGMENTS if PEN[cat].get(s[0], 0) > 0] for cat in CATS}
desc = {
    "奶粉": "1段/2段/3段进阶，喂养主力品类",
    "纸尿裤": "NB/S/M/L/XL尺码进阶，月龄越小渗透越高",
    "辅食": "6月龄后引入，米粉/果泥/零食",
    "洗护": "全周期基础品类，渗透随月龄平稳",
    "玩具": "婴幼期起扩张，学龄前为主力",
    "出行装备": "安全座椅/推车/背带，客单高、频次低",
    "孕产妇用品": "孕期专属：待产包/孕妇装/营养品",
}
for cat in CATS:
    gmv, margin, rf = CAT_ECON[cat]
    rows.append([cat, gmv, margin, rf, f"{cat_segs[cat][0]}~{cat_segs[cat][-1]}", desc[cat]])
write_table(wb, "品类经营口径", f"{BRAND}母婴生命周期CLV｜附件03 品类经营口径表（2025-10版）",
            headers, rows, [14, 20, 10, 10, 16, 64])
write_table(wb, "口径说明", "附件03口径说明", ["项目", "口径"], [
    ["月均GMV(购买月)", "客户当月购买该品类条件下的月均GMV期望（含频次折算），为品类×月龄段渗透率矩阵的乘数。"],
    ["贡献率", "扣平台佣金/履约/分摊后的净贡献利润率，财务部2025-10官方口径。"],
    ["退款率", "品类历史退款占比；净贡献=金额×(1-退款率)×贡献率。"],
    ["适用范围", "所有月龄段预测净贡献与客户历史净贡献均按本表品类口径计算，不按渠道区分贡献率。"],
], [20, 104])
save_wb(wb, os.path.join(ATT, "附件03_品类经营口径表.xlsx"))

# ---------- 7. 附件04 阶段口径与品类迁移率矩阵 ----------
wb = openpyxl.Workbook()
rows = [[s[0], s[1], f"{s[2]}~{s[3]}", s[3] - s[2] + 1,
         "孕期月龄为负（距预产期月数）" if s[1] == "孕期" else ""] for s in SEGMENTS]
rows.append(["—", "超龄", ">60", "—", "预测净贡献=0，仅计历史净贡献"])
write_table(wb, "阶段月龄段定义", "附件04｜生命周期阶段与月龄段定义（LC-004）",
            ["段编号", "阶段", "月龄范围", "段宽(月)", "备注"], rows, [10, 10, 12, 10, 60])
headers = ["品类"] + [s[0] for s in SEGMENTS]
rows = []
for cat in CATS:
    rows.append([cat] + [PEN[cat].get(s[0], 0.0) for s in SEGMENTS])
write_table(wb, "品类迁移率矩阵", "附件04｜品类×月龄段购买渗透率矩阵（当月购买概率）",
            headers, rows, [14] + [8] * len(SEGMENTS))
write_table(wb, "阶段流失率", "阶段进阶流失率与到达概率（LC-006）",
            ["进阶路径", "阶段流失率", "到达概率(自孕期起)", "说明"], [
    ["孕期→新生儿", 0.15, 0.85, "分娩后未转化为母婴会员/转他牌"],
    ["新生儿→婴幼", 0.22, round(0.85 * 0.78, 4), "断奶期/纸尿裤出尺码后流失"],
    ["婴幼→学龄前", 0.18, round(0.85 * 0.78 * 0.82, 4), "高频刚需结束后自然衰减"],
    ["同阶段内", 0, 1.0, "当前阶段到达概率=1，不折减"],
], [18, 12, 20, 56])
write_table(wb, "多孩系数表", "家庭多孩系数（LC-008）",
            ["采用孩次", "预测净贡献系数", "说明"], [
    [1, 1.00, "单孩家庭基准"],
    [2, 1.35, "二孩叠加消耗（纸尿裤/奶粉/辅食复用率低品类叠加更显著）"],
    ["≥3", 1.60, "三孩及以上家庭"],
], [12, 16, 76])
write_table(wb, "矩阵使用说明", "迁移率矩阵使用说明", ["项目", "口径"], [
    ["渗透率", "客户在某月龄段内当月购买该品类的概率；当月多品类独立判定。"],
    ["月龄段净贡献", "段月均净贡献=Σ品类 渗透率×品类月均GMV×(1-退款率)×贡献率，由本附件与附件03复算。"],
    ["品类迁移", "奶粉渗透自S04起升、S07后降；辅食S05引入；纸尿裤渗透随月龄递减但尺码进阶；玩具/洗护向学龄前扩张——矩阵即品类迁移率模型。"],
    ["超龄", "月龄>60不入预测，历史订单月龄段归类按S11口径。"],
], [18, 106])
save_wb(wb, os.path.join(ATT, "附件04_阶段口径与品类迁移率矩阵.xlsx"))

# ---------- 8. 附件05 模型规则与判例输出要求 ----------
wb = openpyxl.Workbook()
rules = [
    ["LC-001", "数据范围", f"全部{N_CUST}户会员（家庭账户），订单历史{WINDOW}，基准日2025-11-01；金额统一人民币元口径。"],
    ["LC-002", "有效订单", "订单状态=已退款不计入有效GMV与净贡献，但计入订单数（行为真实发生）；阶段判定按宝宝月龄，不按订单。"],
    ["LC-003", "历史净贡献", "客户历史净贡献=Σ(有效订单金额×(1-品类退款率)×品类贡献率)，品类口径见附件03。"],
    ["LC-004", "阶段判定", "按基准日宝宝月龄：孕期-9~-1、新生儿0~6、婴幼7~24、学龄前25~60；月龄>60=超龄，预测净贡献=0仍计历史；月龄边界含当月。"],
    ["LC-005", "月龄段净贡献", "段月均净贡献=Σ品类[渗透率(cat,seg)×月均GMV(cat)×(1-退款率cat)×贡献率cat]；月龄段与宽度见附件04。"],
    ["LC-006", "阶段到达概率", "当前阶段到达概率=1；未来阶段=连乘(1-各进阶流失率)：孕期→新生儿15%、新生儿→婴幼22%、婴幼→学龄前18%。自孕期至学龄前累计=0.85×0.78×0.82=0.5437。"],
    ["LC-007", "剩余月数", "当前月龄段剩余月数=段末月龄-当前月龄+1（含当月）；后续段取整段宽度；孕期负月龄同法。"],
    ["LC-008", "多孩系数", "采用孩次1→×1.00、2→×1.35、≥3→×1.60；来源优先级 问卷>收货地址推断>默认1孩；问卷与推断冲突以问卷为准；仅推断来源标注置信度中；系数只作用于阶段进阶预测部分，不回溯历史净贡献。"],
    ["LC-009", "CLV公式与分层", "CLV=历史净贡献+采用孩次系数×Σ段[段净贡献×剩余月数×到达概率]；分层：S级≥¥9,000、A级¥5,500~9,000、B级¥3,000~5,500、C级<¥3,000（占比分母=120）。"],
    ["LC-010", "辅助活跃度与判例", "活跃度分档：最近下单距今≤30天活跃/31~90休眠/>90流失（边界含当日），仅用于报告联动分析，不折减预测值；判例含退款单、月龄边界(24/25、-1/0)、超龄、多孩冲突。"],
]
write_table(wb, "CLV模型规则", f"{BRAND}母婴生命周期CLV模型规则（v2.0，2025-11-01生效）",
            ["规则编号", "规则名称", "规则内容"], rules, [12, 16, 116])
write_table(wb, "多孩判例规则", "多孩系数判例处理（LC-008补充）", ["情形", "处理", "本题实例"], [
    ["问卷与地址推断一致", "按采用孩次取系数", "多数2孩家庭"],
    ["问卷与地址推断冲突", "以问卷为准并在判例表留痕", "CU-009：问卷1孩、推断2孩→采用1孩×1.00"],
    ["问卷缺失、有推断证据", "按推断采用，置信度标注中", "CU-010：推断2孩→×1.35"],
    ["无任何证据", "默认1孩×1.00", "部分C级客户"],
    ["系数作用范围", "只乘在阶段进阶预测净贡献上，不回溯历史净贡献", "全部多孩家庭"],
], [26, 52, 52])
write_table(wb, "输出要求", "CLV报告输出要求", ["模块", "必须包含"], [
    ["结论摘要", "阶段分布、分层分布、CLV合计/均值、Top/Bottom客户、判例计数。"],
    ["月龄段价值表", "11个月龄段净贡献复算值与到达概率，证明矩阵被正确使用。"],
    ["客户CLV明细", "120户全字段：月龄/阶段/孩次系数/历史净贡献/预测净贡献/CLV/分层/活跃度，按CLV降序。"],
    ["价值分层汇总", "S/A/B/C户数、占比(分母120)、CLV合计与均值；S+A集中度。"],
    ["渠道交叉", "6个注册渠道户数、阶段分布、CLV合计/均值、平均孩次。"],
    ["判例与口径", "退款单、月龄边界、超龄、多孩冲突、活跃度边界的处理留痕。"],
], [18, 110])
save_wb(wb, os.path.join(ATT, "附件05_CLV模型规则与输出要求.xlsx"))

# ---------- 9. 交付物 ----------
wb = openpyxl.Workbook()
top3 = clv_list[:3]
bot3 = clv_list[-3:]
summary_rows = [
    ["核算范围", f"{N_CUST}户会员，订单{len(orders)}笔（{WINDOW}），退款单{n_refund}笔", "基准日2025-11-01；模型LC-001~010"],
    ["阶段分布", "；".join(f"{s}{stage_counts.get(s,0)}户" for s in ["孕期", "新生儿", "婴幼", "学龄前", "超龄"]), "孕期为负月龄；超龄>60月预测=0"],
    ["价值分层", f"S{tier_counts['S']}户/A{tier_counts['A']}户/B{tier_counts['B']}户/C{tier_counts['C']}户", "阈值S≥9000/A5500~9000/B3000~5500/C<3000"],
    ["CLV合计", f"¥{total_clv:,.2f}，均值¥{total_clv/N_CUST:,.2f}", f"历史净贡献¥{total_hist:,.2f}+预测净贡献¥{total_pred:,.2f}"],
    ["Top3客户", "；".join(f"{c} ¥{cust[c]['clv']:,.2f}" for c in top3), ""],
    ["Bottom3客户", "；".join(f"{c} ¥{cust[c]['clv']:,.2f}" for c in bot3), ""],
    ["判例计数", f"退款{n_refund}笔/月龄边界4户/超龄{stage_counts.get('超龄',0)}户/多孩冲突1户/活跃度边界4户", "见判例与口径表"],
]
write_table(wb, "结论摘要", f"{BRAND}母婴生命周期CLV核算报告｜结论摘要", ["主题", "结论", "说明"], summary_rows, [16, 66, 60])
rows = []
for s in SEGMENTS:
    rows.append([s[0], s[1], f"{s[2]}~{s[3]}", s[3] - s[2] + 1, round(SEG_NET[s[0]], 2),
                 round(reach("孕期", s[1]), 4)])
write_table(wb, "月龄段价值表", "月龄段预测净贡献与到达概率（自孕期起算）",
            ["段编号", "阶段", "月龄范围", "段宽(月)", "段月均净贡献(元)", "到达概率(自孕期)"], rows,
            [10, 10, 12, 10, 18, 16])
headers = ["客户ID", "注册渠道", "宝宝月龄", "当前段", "当前阶段", "采用孩次", "孩次系数", "订单数", "有效订单", "历史净贡献(元)", "预测净贡献(元)", "CLV(元)", "分层", "活跃度", "距今(天)"]
rows = []
for cid in clv_list:
    c = cust[cid]
    rows.append([cid, c["channel"], c["age"], c["cur_seg"], c["stage"], c["parity"], c["coeff"],
                 c["n_orders"], c["n_valid"], round(c["hist_net"], 2), round(c["pred_adj"], 2),
                 c["clv"], c["tier"], c["band"], c["days_since"]])
write_table(wb, "客户CLV明细", "客户CLV明细（按CLV降序，120户）", headers, rows,
            [10, 14, 10, 8, 10, 10, 10, 8, 10, 14, 16, 12, 8, 8, 10])
rows = []
for t in "SABC":
    members = [c for c in cids if cust[c]["tier"] == t]
    lo, hi = next((x[1], x[2]) for x in TIERS if x[0] == t)
    rng = f"≥¥{lo:,}" if hi is None else (f"¥{lo:,}~{hi:,}" if lo > 0 else f"<¥{hi:,}")
    rows.append([t + "级", rng, len(members), f"{len(members)/N_CUST*100:.1f}%",
                 round(tier_clv[t], 2), round(tier_clv[t] / len(members), 2),
                 "；".join(f"{s}{dict(Counter(cust[c]['stage'] for c in members)).get(s,0)}户" for s in ["孕期", "新生儿", "婴幼", "学龄前", "超龄"])])
write_table(wb, "价值分层汇总", "CLV价值分层汇总（占比分母=120）",
            ["分层", "阈值", "户数", "占比", "分层CLV合计(元)", "平均CLV(元)", "阶段分布"], rows,
            [8, 14, 8, 8, 16, 14, 76])
rows = []
for ch in CHANNELS:
    a = chan_agg[ch]
    rows.append([ch, a["n"], a["stages"].get("孕期", 0), a["stages"].get("新生儿", 0),
                 a["stages"].get("婴幼", 0), a["stages"].get("学龄前", 0), a["stages"].get("超龄", 0),
                 a["clv_sum"], a["clv_avg"], a["pred_avg"], a["parity_avg"]])
write_table(wb, "渠道CLV交叉", "注册渠道×阶段×CLV交叉分析",
            ["注册渠道", "户数", "孕期", "新生儿", "婴幼", "学龄前", "超龄", "CLV合计(元)", "平均CLV(元)", "平均预测净贡献(元)", "平均孩次"], rows,
            [14, 8, 8, 8, 8, 8, 8, 16, 14, 18, 10])
band_rows = []
for b in ["活跃", "休眠", "流失"]:
    members = [c for c in cids if cust[c]["band"] == b]
    band_rows.append([b, len(members), round(sum(cust[c]["clv"] for c in members) / len(members), 2),
                      "≤30天" if b == "活跃" else ("31~90天" if b == "休眠" else ">90天")])
case_rows = [
    ["退款单", f"{n_refund}笔（{'、'.join(refund_ids)}）", "不计有效GMV/净贡献，计订单数", "LC-002"],
    ["月龄边界24/25", "CU-005(24月婴幼S08末月) vs CU-006(25月学龄前S09)", "段剩余月数与到达概率不同", "LC-004/007"],
    ["月龄边界-1/0", "CU-003(-1月孕晚期) vs CU-004(0月新生儿)", "跨阶段进阶点", "LC-004"],
    ["超龄", f"{stage_counts.get('超龄',0)}户（CU-007/CU-008等月龄>60）", "预测净贡献=0，CLV=历史净贡献", "LC-004"],
    ["多孩冲突", "CU-009问卷1孩/推断2孩→采用1孩×1.00", "问卷优先", "LC-008"],
    ["多孩推断", "CU-010问卷缺失、推断2孩→×1.35置信中；CU-011问卷3孩→×1.60", "优先级与置信度", "LC-008"],
    ["活跃度边界", "CU-012(30天)活跃、CU-013(31天)/CU-023(90天)休眠、CU-022(91天)流失", "边界含当日", "LC-010"],
]
write_table(wb, "活跃度与判例", "活跃度联动与判例留痕",
            ["判例", "对象", "处理", "依据"], [
    ["活跃度分布", f"活跃{band_counts['活跃']}户/休眠{band_counts['休眠']}户/流失{band_counts['流失']}户",
     f"平均CLV：活跃¥{band_rows[0][2]:,}、休眠¥{band_rows[1][2]:,}、流失¥{band_rows[2][2]:,}", "LC-010"],
] + case_rows, [16, 74, 40, 12])
write_table(wb, "复算口径", "复算口径与自洽校验", ["项目", "口径"], [
    ["段净贡献", "段月均净贡献=Σ品类[渗透率×月均GMV×(1-退款率)×贡献率]，可由附件03+04逐段复算。"],
    ["预测净贡献", "Σ段[段净贡献×剩余月数×到达概率]×采用孩次系数；到达概率=连乘(1-阶段流失率)。"],
    ["历史净贡献", "附件02有效订单Σ金额×(1-品类退款率)×品类贡献率。"],
    ["CLV", "历史净贡献+预测净贡献（系数已乘）；分层阈值S≥9000/A≥5500/B≥3000。"],
    ["一致性", f"明细120户CLV合计=分层合计=¥{total_clv:,.2f}；订单{len(orders)}笔=有效{sum(c['n_valid'] for c in cust.values())}笔+退款{n_refund}笔。"],
], [18, 110])
save_wb(wb, os.path.join(DEL, REPORT_NAME))

# ---------- 10. stats.json ----------
stats = {
    "tid": TID, "brand": BRAND, "baseline": BASELINE.isoformat(), "window": WINDOW,
    "n_customers": N_CUST, "n_orders": len(orders), "n_valid_orders": sum(c["n_valid"] for c in cust.values()),
    "n_refund": n_refund, "refund_ids": refund_ids,
    "seg_net": {k: round(v, 4) for k, v in SEG_NET.items()},
    "reach_from_pregnancy": {s: round(reach("孕期", s), 4) for s in STAGES},
    "stage_counts": dict(stage_counts), "tier_counts": dict(tier_counts),
    "tier_clv": tier_clv, "band_counts": dict(band_counts),
    "total_clv": total_clv, "total_hist_net": total_hist, "total_pred_net": total_pred,
    "avg_clv": round(total_clv / N_CUST, 2),
    "top3": [{"cid": c, "clv": cust[c]["clv"], "stage": cust[c]["stage"], "parity": cust[c]["parity"]} for c in top3],
    "bottom3": [{"cid": c, "clv": cust[c]["clv"], "stage": cust[c]["stage"]} for c in bot3],
    "channel_agg": chan_agg,
    "stage_clv_avg": {s: round(sum(cust[c]["clv"] for c in cids if cust[c]["stage"] == s) / max(1, sum(1 for c in cids if cust[c]["stage"] == s)), 2) for s in ["孕期", "新生儿", "婴幼", "学龄前", "超龄"]},
    "band_clv_avg": {b: round(sum(cust[c]["clv"] for c in cids if cust[c]["band"] == b) / max(1, sum(1 for c in cids if cust[c]["band"] == b)), 2) for b in ["活跃", "休眠", "流失"]},
    "cases": {
        cid: {"age": cust[cid]["age"], "stage": cust[cid]["stage"], "parity": cust[cid]["parity"],
              "src": cust[cid]["src"], "coeff": cust[cid]["coeff"], "clv": cust[cid]["clv"],
              "band": cust[cid]["band"], "days": cust[cid]["days_since"],
              "pred_adj": round(cust[cid]["pred_adj"], 2), "hist_net": cust[cid]["hist_net"],
              "cur_seg": cust[cid]["cur_seg"], "cur_rem": cust[cid]["cur_rem"], "note": cust[cid]["note"]}
        for cid in stage_seg_case.values()
    },
    "clv_rank": [(c, cust[c]["clv"]) for c in clv_list],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: cust={N_CUST} orders={len(orders)} valid={stats['n_valid_orders']} refund={n_refund}")
print("stage:", dict(stage_counts), "| tier:", dict(tier_counts), "| band:", dict(band_counts))
print(f"total_clv={total_clv} avg={stats['avg_clv']} hist={total_hist} pred={total_pred}")
print("seg_net:", {k: round(v, 2) for k, v in SEG_NET.items()})
print("top3:", stats["top3"], "bot3:", stats["bottom3"])
print("chan:", {ch: (chan_agg[ch]['n'], chan_agg[ch]['clv_avg']) for ch in CHANNELS})
