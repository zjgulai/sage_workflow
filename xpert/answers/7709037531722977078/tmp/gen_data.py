#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531722977078 推荐搜索算法运营工作流 > 训练推荐排序模型（wave07 T10）
场景：棉朵母婴跨境平台BloomBaby。黑五-网一大促周（2025-11-28~12-02）已结束，
线上CTR单目标模型 rank_ctr_v2025.12.05 大促期点击率达标但下单转化与GMV不达
业务预期，须在双12大促（2025-12-10~12-13，预热12-08）前完成多目标排序候选
rank_mo_v2025.12.12（CTR+CVR+GMV三塔）的权重寻优训练评估与上线决策。
基准日=2025-12-05。训练窗=2025-11-28~12-02（5天），验证窗=2025-12-03~12-04（2天）。
与参考题（7705057749708967722，T9样本构造/负采样k寻优）差异：
候选差异维度=损失权重组（w_ctr/w_cvr/w_gmv）而非负采样k；新增GMV回归目标与
RPM口径；评估=16组粗网格→MO-03综合分Top4→精评门槛→入选/回退/淘汰。
产出：attachments 5份 + deliverables 1份 + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可由附件独立复算。
"""
import json, os, sys, random
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from openpyxl.styles import PatternFill
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037531722977078")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

BASELINE_DATE = "2025-12-05"
TRAIN_DAYS = ["2025-11-28", "2025-11-29", "2025-11-30", "2025-12-01", "2025-12-02"]
VALID_DAYS = ["2025-12-03", "2025-12-04"]
DAYS = [(d, "train") for d in TRAIN_DAYS] + [(d, "train" if False else "valid") for d in VALID_DAYS]
DAY_FACTOR = {"2025-11-28": 1.28, "2025-11-29": 1.10, "2025-11-30": 1.00,
              "2025-12-01": 1.22, "2025-12-02": 0.94, "2025-12-03": 0.68, "2025-12-04": 0.62}
DAY_TAG = {"2025-11-28": "黑五", "2025-11-29": "黑五周末", "2025-11-30": "大促期",
           "2025-12-01": "网一", "2025-12-02": "大促尾声", "2025-12-03": "回落期", "2025-12-04": "回落期"}

# (流量位, 日均曝光基数, CTR, 加购/点击, CVR下单/点击, AOV美元)
POSITIONS = [
    ("首页猜你喜欢", 8_900_000, 0.079, 0.135, 0.051, 44.6),
    ("搜索结果",     6_300_000, 0.104, 0.156, 0.069, 48.9),
    ("详情页关联",   4_200_000, 0.061, 0.128, 0.047, 41.2),
    ("购物车推荐",   2_300_000, 0.115, 0.168, 0.082, 53.5),
    ("推送召回",     1_600_000, 0.046, 0.096, 0.029, 35.8),
]
CATEGORIES = ["纸尿裤耗材", "喂养用品", "洗护用品", "玩具早教", "出行大件", "家居寝居"]
CAT_SHARE = {
    "impr":  [0.24, 0.17, 0.15, 0.14, 0.16, 0.14],
    "click": [0.25, 0.18, 0.15, 0.13, 0.15, 0.14],
    "cart":  [0.27, 0.17, 0.15, 0.12, 0.15, 0.14],
    "order": [0.27, 0.17, 0.14, 0.12, 0.16, 0.14],
    "gmv":   [0.20, 0.14, 0.10, 0.13, 0.31, 0.12],
}
assert all(abs(sum(v) - 1.0) < 1e-9 for v in CAT_SHARE.values())

rng = random.Random(20251205)

def noise(scale=0.03):
    return 1.0 + (rng.random() - 0.5) * 2 * scale

# ============ 附件01 sheet1：日×流量位样本量 ============
pos_rows = []          # (date, tag, window, pos, impr, click, cart, order, gmv)
day_tot = {}           # date -> dict
for d, win in DAYS:
    dt = dict(impr=0, click=0, cart=0, order=0, gmv=0.0)
    for pos, base, ctr, cart_r, cvr, aov in POSITIONS:
        impr = round(base * DAY_FACTOR[d] * noise(0.04))
        click = round(impr * ctr * noise(0.03))
        cart = round(click * cart_r * noise(0.04))
        order = round(click * cvr * noise(0.04))
        order = min(order, click)
        cart = min(cart, click)
        gmv = round(order * aov * noise(0.03), 2)
        pos_rows.append((d, DAY_TAG[d], win, pos, impr, click, cart, order, gmv))
        dt["impr"] += impr; dt["click"] += click; dt["cart"] += cart
        dt["order"] += order; dt["gmv"] += gmv
    day_tot[d] = dt

def wsum(win, key):
    return sum(day_tot[d][key] for d, w in DAYS if w == win)

T = {k: wsum("train", k) for k in ("impr", "click", "cart", "order", "gmv")}
V = {k: wsum("valid", k) for k in ("impr", "click", "cart", "order", "gmv")}
T["gmv"] = round(T["gmv"], 2); V["gmv"] = round(V["gmv"], 2)

# ============ 附件01 sheet2：日×类目样本量（当日总量按类目份额切分，尾类补齐） ============
cat_rows = []
for d, win in DAYS:
    for metric, col in (("impr", 4), ("click", 5), ("cart", 6), ("order", 7)):
        pass
    vals = {}
    for metric in ("impr", "click", "cart", "order"):
        tot = day_tot[d][metric]
        parts = [round(tot * s) for s in CAT_SHARE[metric][:-1]]
        parts.append(tot - sum(parts))
        vals[metric] = parts
    gtot = day_tot[d]["gmv"]
    gparts = [round(gtot * s, 2) for s in CAT_SHARE["gmv"][:-1]]
    gparts.append(round(gtot - sum(gparts), 2))
    vals["gmv"] = gparts
    for i, cat in enumerate(CATEGORIES):
        cat_rows.append((d, DAY_TAG[d], win, cat,
                         vals["impr"][i], vals["click"][i], vals["cart"][i],
                         vals["order"][i], vals["gmv"][i]))

# ============ 附件01 sheet3：特征日志抽样800条（分层样本） ============
# 结构：400点击样本（其中加购120、下单40）+400未点击；标签层级0违规
TIERS = ["高活跃", "中活跃", "低活跃", "新客"]
PRICE_BANDS = ["$0-15", "$15-30", "$30-60", "$60-120", "$120+"]
MERCHANT_LEVELS = ["KA品牌", "腰部商家", "白牌新店", "自营"]
SITES = ["US", "EU-DE", "EU-UK", "MX"]
feat_rows = []
srng = random.Random(7700758)
for i in range(800):
    sid = f"F{i+1:04d}"
    if i < 400:  # 点击样本
        label_click = 1
        if i < 40:
            label_cart, label_order = (1 if srng.random() < 0.8 else 0), 1
        elif i < 160:
            label_cart, label_order = 1, 0
        else:
            label_cart, label_order = 0, 0
    else:
        label_click = label_cart = label_order = 0
    cat = CATEGORIES[srng.randrange(6)]
    aov_map = dict(zip(CATEGORIES, [38.5, 42.0, 24.5, 36.8, 128.0, 52.5]))
    amt = round(aov_map[cat] * (0.55 + srng.random() * 0.9), 2) if label_order else 0.0
    feat_rows.append([sid, TIERS[srng.randrange(4)], PRICE_BANDS[srng.randrange(5)],
                      MERCHANT_LEVELS[srng.randrange(4)], SITES[srng.randrange(4)],
                      cat, POSITIONS[srng.randrange(5)][0],
                      label_click, label_cart, label_order, amt])
# 校验标签层级与GMV一致性（0违规）
viol = sum(1 for r in feat_rows if (r[8] == 1 and r[7] != 1) or (r[9] == 1 and r[7] != 1)
           or (r[9] == 1) != (r[10] > 0))
assert viol == 0, f"标签层级违规 {viol}"
# 缺失注入：价格带17(2.1%) 商家层级14(1.8%) 用户活跃层9(1.1%) 站点3(0.4%)
MISS = {"价格带": (2, 17), "商家层级": (3, 14), "用户活跃层": (1, 9), "站点": (4, 3)}
mrng = random.Random(31415)
miss_stat = {}
for name, (col, cnt) in MISS.items():
    idx = mrng.sample(range(800), cnt)
    for i in idx:
        feat_rows[i][col] = ""
    miss_stat[name] = cnt

# ============ 训练窗口聚合与负采样验算 ============
unclicked = T["impr"] - T["click"]
K_NEG = 6
keep_neg = round(unclicked / K_NEG)
train_set = T["click"] + keep_neg
pos_rate = T["click"] / train_set * 100
ctr_t = T["click"] / T["impr"] * 100
cart_t = T["cart"] / T["click"] * 100
cvr_t = T["order"] / T["click"] * 100
ctr_v = V["click"] / V["impr"] * 100
cart_v = V["cart"] / V["click"] * 100
cvr_v = V["order"] / V["click"] * 100
rpm_v = V["gmv"] / V["impr"] * 1000          # 验证集实测RPM（$/千次曝光）=C0基线RPM口径
BASE_RPM = round(rpm_v, 1)

# ============ 基线与候选指标 ============
C0 = dict(name="C0_线上CTR单目标版", model="rank_ctr_v2025.12.05",
          w=("-", "-", "-"), ctr_auc=0.7802, cvr_auc=0.7961, ndcg=0.3488,
          rpm=BASE_RPM, logloss=0.4558, p99=43, cov=95.8)
# 粗网格16组：w_ctr∈{0.6,0.8,1.0,1.2}×w_cvr∈{0.7,1.0}×w_gmv∈{0.7,1.2}
GRID = [
    ("W-01", 0.6, 0.7, 0.7, 0.7774, 0.7985, 0.009),
    ("W-02", 0.6, 0.7, 1.2, 0.7762, 0.7998, 0.034),
    ("W-03", 0.6, 1.0, 0.7, 0.7778, 0.8032, 0.021),
    ("W-04", 0.6, 1.0, 1.2, 0.7771, 0.8130, 0.131),
    ("W-05", 0.8, 0.7, 0.7, 0.7790, 0.7989, 0.006),
    ("W-06", 0.8, 0.7, 1.2, 0.7780, 0.8005, 0.029),
    ("W-07", 0.8, 1.0, 0.7, 0.7796, 0.8041, 0.018),
    ("W-08", 0.8, 1.0, 1.2, 0.7799, 0.8102, 0.089),
    ("W-09", 1.0, 0.7, 0.7, 0.7806, 0.7974, 0.002),
    ("W-10", 1.0, 0.7, 1.2, 0.7794, 0.7991, 0.031),
    ("W-11", 1.0, 1.0, 0.7, 0.7810, 0.8048, 0.015),
    ("W-12", 1.0, 1.0, 1.2, 0.7821, 0.8098, 0.094),
    ("W-13", 1.2, 0.7, 0.7, 0.7822, 0.7958, -0.008),
    ("W-14", 1.2, 0.7, 1.2, 0.7809, 0.7976, 0.024),
    ("W-15", 1.2, 1.0, 0.7, 0.7826, 0.8031, 0.009),
    ("W-16", 1.2, 1.0, 1.2, 0.7849, 0.8055, 0.055),
]
def score_of(ctr_auc, cvr_auc, rpm):
    return 100 * (0.30 * ctr_auc / C0["ctr_auc"] + 0.40 * cvr_auc / C0["cvr_auc"]
                  + 0.30 * rpm / BASE_RPM)

grid_rows = []
for gid, wc, wv, wg, ca, cv, u in GRID:
    rpm = round(BASE_RPM * (1 + u), 1)
    sc = score_of(ca, cv, rpm)
    grid_rows.append([gid, wc, wv, wg, ca, cv, rpm, round(sc, 2)])
ranked = sorted(range(16), key=lambda i: -grid_rows[i][7])
for rk, i in enumerate(ranked, 1):
    grid_rows[i].append(rk)
    grid_rows[i].append("入选精评" if rk <= 4 else "—")
TOP4 = [grid_rows[i][0] for i in ranked[:4]]
assert TOP4 == ["W-04", "W-12", "W-08", "W-16"], TOP4

# 精评完整指标（与网格CTR-AUC/CVR-AUC/RPM一致）+工程指标
EVAL = {
    "W-04": dict(ndcg=0.3540, logloss=0.4510, p99=44, cov=96.6),
    "W-08": dict(ndcg=0.3561, logloss=0.4502, p99=45, cov=96.1),
    "W-12": dict(ndcg=0.3584, logloss=0.4498, p99=46, cov=96.3),
    "W-16": dict(ndcg=0.3552, logloss=0.4490, p99=52, cov=97.0),
}
CAND_NAMES = {"W-04": "F4_强GMV偏置版(0.6/1.0/1.2)", "W-08": "F2_GMV偏置版(0.8/1.0/1.2)",
              "W-12": "F1_均衡GMV增强版(1.0/1.0/1.2)", "W-16": "F3_高权重激进版(1.2/1.0/1.2)"}

# 门槛
G_CTR = round(C0["ctr_auc"] - 0.002, 4)      # 0.7782
G_CVR = round(C0["cvr_auc"] + 0.005, 4)      # 0.8011
G_RPM = round(BASE_RPM * 1.03, 1)
G_NDCG = round(C0["ndcg"] + 0.003, 4)        # 0.3518
G_SCORE = 102.0
G_P99, G_COV = 50, 95.0

def judge(gid):
    row = next(r for r in grid_rows if r[0] == gid)
    e = EVAL[gid]
    g1 = row[4] >= G_CTR and row[5] >= G_CVR and row[6] >= G_RPM
    g2 = e["ndcg"] >= G_NDCG
    g3 = row[7] >= G_SCORE
    g4 = e["p99"] <= G_P99 and e["cov"] >= G_COV
    fails = []
    if row[4] < G_CTR: fails.append("CTR-AUC降级超限")
    if row[5] < G_CVR: fails.append("CVR-AUC未达门槛")
    if row[6] < G_RPM: fails.append("RPM未达门槛")
    if not g2: fails.append("NDCG@10未达门槛")
    if not g3: fails.append("综合分<102")
    if e["p99"] > G_P99: fails.append("p99超标")
    if e["cov"] < G_COV: fails.append("覆盖率不达标")
    return g1, g2, g3, g4, fails

VERDICT = {}
for gid in TOP4:
    g1, g2, g3, g4, fails = judge(gid)
    VERDICT[gid] = dict(g1=g1, g2=g2, g3=g3, g4=g4, fails=fails,
                        allpass=(g1 and g2 and g3 and g4))
SELECT = "W-12"; FALLBACK = "W-08"; ELIM = ["W-04", "W-16"]
assert VERDICT["W-12"]["allpass"] and VERDICT["W-08"]["allpass"]
assert not VERDICT["W-04"]["allpass"] and VERDICT["W-04"]["fails"] == ["CTR-AUC降级超限"]
assert not VERDICT["W-16"]["allpass"] and VERDICT["W-16"]["fails"] == ["p99超标"]

# ============ 附件02 规则 ============
S_RULES = [
    ["S-01", "数据范围与分母口径", "日志=推荐服务曝光→点击→加购→下单全链路（黑五-网一周全量）；CTR分母=曝光PV，加购率/CVR分母=点击PV；GMV=Σ订单实付金额，RPM=GMV÷曝光PV×1000（$/千次曝光）。", "口径声明"],
    ["S-02", "时间切分", "训练集=2025-11-28~12-02（黑五-网一5天），验证集=2025-12-03~12-04（回落期2天），两窗口不重叠；2025-11-08~11-27（双11尾段+日常期）已由rank_ctr_v2025.12.05训练消费，不入本次增量训练（退货高峰与日常期流量结构差异大）。", "切分不合规→样本污染"],
    ["S-03", "负采样", "未点击样本=曝光PV-点击PV；保留=round(未点击/k)，点击样本全保留；本次四候选统一k=6（权重寻优不改变采样率）；验证集不做负采样，保持真实流量分布。", "按公式复算"],
    ["S-04", "标签层级", "label_cart=1⇒label_click=1；label_order=1⇒label_click=1；order_amount>0⇔label_order=1；加购与下单互不蕴含（立即购买可不经过加购）。", "层级违规样本剔除"],
    ["S-05", "GMV标签口径", "order_amount=订单实付美元（含商品金额，不含运费/税费；剔除未支付与已取消订单）；GMV塔回归目标=log1p(order_amount)×label_order，未下单样本回归目标=0。", "币种USD"],
    ["S-06", "黑名单特征", "禁止入模：user_id明文/设备ID/搜索词原文/商品标题文本/未来窗行为（item_7d_sales、未来48h转化标记）/商家结算字段。", "残留=0"],
    ["S-07", "缺失处理", "特征缺失率<5%→按'未知'分桶保留；≥5%→特征剔除；黑名单特征0残留。", "抽样统计口径"],
    ["S-08", "样本量护栏", "采样后训练集总规模≥1,000万；点击正样本≥500万；加购正样本≥100万；下单正样本≥40万（三目标均须有足够正样本支撑）。", "任一不达→暂停训练"],
]
MO_RULES = [
    ["MO-01", "三目标标签", "label_ctr=label_click（CTR塔，二分类CE）；label_cvr=label_order（CVR塔，二分类CE）；target_gmv=log1p(order_amount)×label_order（GMV塔，MSE）。", "三塔共享表征"],
    ["MO-02", "多目标损失", "L = w_ctr·CE_ctr + w_cvr·CE_cvr + w_gmv·MSE_gmv；权重组=附件03粗网格16组（w_ctr∈{0.6,0.8,1.0,1.2}×w_cvr∈{0.7,1.0}×w_gmv∈{0.7,1.2}）。", "权重即候选差异维度"],
    ["MO-03", "综合分", "Score=100×(0.30×CTR-AUC/基线CTR-AUC + 0.40×CVR-AUC/基线CVR-AUC + 0.30×RPM/基线RPM)；基线=C0线上CTR单目标模型（rank_ctr_v2025.12.05：CTR-AUC=0.7802、CVR-AUC=0.7961、RPM=验证集实测值），基线Score=100。", "权重0.30/0.40/0.30"],
    ["MO-04", "寻优流程", "粗网格16组离线评估→按MO-03综合分降序取Top4→附件04精评（全指标+工程指标）→按附件05 G-01~G-05门槛判定→入选/次优回退/淘汰。", "先寻优后判定"],
]

# ============ 附件05 门槛与灰度规则 ============
G_RULES = [
    ["G-01", "三目标门槛", f"vs基线C0：CTR-AUC≥{G_CTR}（基线0.7802-0.002降级容忍）；CVR-AUC≥{G_CVR}（基线0.7961+0.005）；RPM≥{G_RPM}（基线×1.03）。三项须同时满足。", "降级超限/未达门槛→淘汰"],
    ["G-02", "排序质量门槛", f"NDCG@10≥{G_NDCG}（基线0.3488+0.003）。", "未达→淘汰"],
    ["G-03", "候选池", f"综合分（MO-03）≥{G_SCORE:.0f}方可进入候选池；综合分<102者直接淘汰。", "未达→淘汰"],
    ["G-04", "工程门槛", f"推理p99延迟≤{G_P99}ms；特征覆盖率≥{G_COV:.0f}%。", "未达→淘汰"],
    ["G-05", "决策顺序", "对Top4按综合分降序检查G-01~G-04：首个全达标者入选；其余全达标者按综合分排序列入回退备选；任一门槛不达标即淘汰并说明命中的门槛。", "决策留痕"],
    ["G-06", "灰度节奏", "12-06起5%→12-07 25%→12-08 50%→12-09 100%，每档观察≥24h；双12预热（12-08）前须完成50%档验证，大促首日（12-10）前全量。", "异常即停档"],
    ["G-07", "护栏指标", "灰度期vs基线分桶对照：CTR≥-2%、CVR≥-3%、RPM≥-3%；新品/新店曝光占比≥10%；任一触线→自动回退。", "护栏是硬线"],
    ["G-08", "回退与监控", "回退目标=rank_ctr_v2025.12.05（秒级切回）；上线后14天日报监控CTR/CVR/RPM/NDCG@10/新品曝光占比；异常48h内复盘。", "监控闭环"],
]

# ============ xlsx 输出助手 ============
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")

def emit(filename, sheet_title, title, headers, rows, widths, notes):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_title
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))
    r = 3
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(row=r, column=j, value=v)
        r += 1
    if notes:
        r += 1
        for n in notes:
            ws.cell(row=r, column=1, value=n)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
            r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=3)
    wb.save(filename)

fmt = lambda n: f"{n:,}"

# ---- 附件01 训练样本数据（3 sheets） ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "日×流量位样本量"
hdr = ["日期", "大促节点", "窗口", "流量位", "曝光PV", "点击PV", "加购PV", "下单PV", "GMV美元"]
write_title(ws, "棉朵BloomBaby · 附件01 训练样本数据·日×流量位（黑五-网一周2025-11-28~12-04，train=11-28~12-02/valid=12-03~04）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(pos_rows):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [11, 10, 7, 13, 13, 12, 11, 10, 13]); wrap_all(ws, min_row=3)
r = 3 + len(pos_rows) + 1
ws.cell(row=r, column=1, value="口径说明：①train=2025-11-28~12-02、valid=2025-12-03~12-04（S-02）；②CTR分母=曝光PV、加购率/CVR分母=点击PV、RPM=GMV÷曝光×1000；③本表与日×类目表同源于推荐服务全链路日志，两表各日总量一致。")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))

ws2 = wb.create_sheet("日×类目样本量")
hdr2 = ["日期", "大促节点", "窗口", "一级类目", "曝光PV", "点击PV", "加购PV", "下单PV", "GMV美元"]
write_title(ws2, "棉朵BloomBaby · 附件01 训练样本数据·日×类目（6类目×7天=42行）", len(hdr2))
for j, h in enumerate(hdr2, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr2))
for i, row in enumerate(cat_rows):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
autowidth(ws2, [11, 10, 7, 12, 13, 12, 11, 10, 13]); wrap_all(ws2, min_row=3)
r = 3 + len(cat_rows) + 1
ws2.cell(row=r, column=1, value="口径说明：①类目口径=平台一级类目6类；②每日各指标类目合计=日×流量位表当日合计（用于类目分布稳定性核对）；③出行大件GMV份额高于曝光份额（高客单）。")
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr2))

ws3 = wb.create_sheet("特征日志抽样")
hdr3 = ["样本ID", "用户活跃层", "价格带", "商家层级", "站点", "一级类目", "流量位",
        "label_click", "label_cart", "label_order", "order_amount_usd"]
write_title(ws3, "棉朵BloomBaby · 附件01 特征日志分层抽样800条（点击400+未点击400，抽样比例不代表真实分布）", len(hdr3))
for j, h in enumerate(hdr3, 1):
    ws3.cell(row=2, column=j, value=h)
style_header(ws3, 2, len(hdr3))
for i, row in enumerate(feat_rows):
    for j, v in enumerate(row, 1):
        ws3.cell(row=3 + i, column=j, value=v)
autowidth(ws3, [8, 10, 9, 10, 8, 11, 12, 10, 10, 11, 16]); wrap_all(ws3, min_row=3)
r = 3 + len(feat_rows) + 1
ws3.cell(row=r, column=1, value="口径说明：①本抽样为分层样本（点击400条中含加购120/下单40，未点击400条），用于标签层级、GMV标签一致性、特征缺失与黑名单残留体检，比例不代表真实流量分布；②空白=缺失，缺失率按800条分母统计；③label_click/label_cart/label_order∈{0,1}，层级约束见S-04；order_amount单位美元（S-05）。")
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr3))
wb.save(os.path.join(ATT, "附件01_训练样本数据.xlsx"))

# ---- 附件02 样本构建与多目标训练规则（2 sheets） ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "样本构建规则S-01~08"
hdr = ["规则编号", "规则名称", "规则内容/公式", "处置/说明"]
write_title(ws, "棉朵BloomBaby · 附件02 样本构建规则（S-01~S-08）· 训练窗2025-11-28~12-02/验证窗12-03~04", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(S_RULES):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [9, 18, 105, 18]); wrap_all(ws, min_row=3)
r = 3 + len(S_RULES) + 1
ws.cell(row=r, column=1, value="口径说明：S-01~S-08为样本层规则；与下方MO-01~MO-04共同构成多目标训练评估的完整规则集。")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))

ws2 = wb.create_sheet("多目标训练规则MO-01~04")
write_title(ws2, "棉朵BloomBaby · 附件02 多目标训练规则（MO-01~MO-04）· CTR+CVR+GMV三塔", len(hdr))
for j, h in enumerate(hdr, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr))
for i, row in enumerate(MO_RULES):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
autowidth(ws2, [9, 18, 105, 18]); wrap_all(ws2, min_row=3)
r = 3 + len(MO_RULES) + 1
ws2.cell(row=r, column=1, value="口径说明：三塔共享底层表征、独立塔头；权重寻优只改损失权重，模型结构/特征/采样率不变（k=6，S-03），保证候选间可比。")
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))
wb.save(os.path.join(ATT, "附件02_样本构建与多目标训练规则.xlsx"))

# ---- 附件03 权重寻优网格结果 ----
rows3 = [["C0(基线)", "-", "-", "-", C0["ctr_auc"], C0["cvr_auc"], C0["rpm"], 100.00, "—", "线上CTR单目标 rank_ctr_v2025.12.05"]]
for r_ in grid_rows:
    gid, wc, wv, wg, ca, cv, rpm, sc, rk, tag = r_
    rows3.append([gid, wc, wv, wg, ca, cv, rpm, sc, rk, tag])
emit(os.path.join(ATT, "附件03_权重寻优网格结果.xlsx"), "权重寻优粗网格",
     "棉朵BloomBaby · 附件03 权重寻优粗网格16组（w_ctr×w_cvr×w_gmv）· 验证窗2025-12-03~04",
     ["组合ID", "w_ctr", "w_cvr", "w_gmv", "CTR-AUC", "CVR-AUC", "RPM($/千次曝光)", "综合分(MO-03)", "综合分排名", "是否入选精评"],
     rows3,
     [9, 7, 7, 7, 9, 9, 15, 13, 11, 16],
     ["口径说明：①粗网格=w_ctr∈{0.6,0.8,1.0,1.2}×w_cvr∈{0.7,1.0}×w_gmv∈{0.7,1.2}共16组（MO-02）；②综合分=100×(0.30×CTR-AUC/0.7802+0.40×CVR-AUC/0.7961+0.30×RPM/基线RPM)，基线C0 Score=100（MO-03）；③按综合分降序取Top4进入附件04精评（MO-04）；④RPM=预估GMV/千次曝光（美元），分母=验证集曝光PV。"])

# ---- 附件04 离线评估结果（精评） ----
hdr4 = ["候选", "权重组(w_ctr/w_cvr/w_gmv)", "CTR-AUC", "CVR-AUC", "NDCG@10",
        "RPM($/千次曝光)", "LogLoss_ctr", "p99延迟ms", "特征覆盖率%", "综合分(MO-03)", "门槛判定"]
rows4 = [["C0_线上CTR单目标版", "-/-/-", C0["ctr_auc"], C0["cvr_auc"], C0["ndcg"],
          C0["rpm"], C0["logloss"], C0["p99"], C0["cov"], 100.00, "基线"]]
for gid in TOP4:
    row = next(r for r in grid_rows if r[0] == gid)
    e = EVAL[gid]; vd = VERDICT[gid]
    rows4.append([CAND_NAMES[gid], f"{row[1]}/{row[2]}/{row[3]}", row[4], row[5],
                  e["ndcg"], row[6], e["logloss"], e["p99"], e["cov"], row[7],
                  "全达标" if vd["allpass"] else "不达标：" + "、".join(vd["fails"])])
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "精评指标表"
write_title(ws, "棉朵BloomBaby · 附件04 离线评估结果·精评（Top4候选+C0基线，验证窗2025-12-03~04）", len(hdr4))
for j, h in enumerate(hdr4, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr4))
for i, row in enumerate(rows4):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
    if rows4[i][10].startswith("不达标"):
        ws.cell(row=3 + i, column=11).fill = WARN_FILL
autowidth(ws, [24, 18, 9, 9, 9, 15, 11, 10, 12, 13, 26]); wrap_all(ws, min_row=3)
r = 3 + len(rows4) + 1
ws.cell(row=r, column=1, value=f"口径说明：①门槛判定按附件05 G-01~G-04（CTR-AUC≥{G_CTR}/CVR-AUC≥{G_CVR}/RPM≥{G_RPM}/NDCG@10≥{G_NDCG}/综合分≥102/p99≤50ms/覆盖率≥95%）；②LogLoss_ctr为CTR塔口径；③RPM分母=验证集曝光PV。")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr4))

ws2 = wb.create_sheet("验证集规模核对")
hdr4b = ["核对项", "数值", "口径/公式", "核对结论"]
rows4b = [
    ["验证集曝光PV", fmt(V["impr"]), "附件01日×流量位表12-03~04曝光求和", "一致"],
    ["验证集点击PV", fmt(V["click"]), "同上点击求和", "一致"],
    ["验证集加购PV", fmt(V["cart"]), "同上加购求和", "一致"],
    ["验证集下单PV", fmt(V["order"]), "同上下单求和", "一致"],
    ["验证集GMV美元", fmt(V["gmv"]), "同上GMV求和", "一致"],
    ["验证集CTR", f"{ctr_v:.2f}%", "点击÷曝光", "与精评输入一致"],
    ["验证集CVR", f"{cvr_v:.2f}%", "下单÷点击", "与精评输入一致"],
    ["验证集实测RPM", f"{rpm_v:.1f}", "GMV÷曝光×1000", "=C0基线RPM口径"],
    ["验证集未做负采样", "—", "S-03：验证集保持真实流量分布", "一致"],
]
write_title(ws2, "棉朵BloomBaby · 附件04 离线评估结果·验证集规模核对", len(hdr4b))
for j, h in enumerate(hdr4b, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr4b))
for i, row in enumerate(rows4b):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
autowidth(ws2, [16, 16, 44, 16]); wrap_all(ws2, min_row=3)
wb.save(os.path.join(ATT, "附件04_离线评估结果.xlsx"))

# ---- 附件05 上线门槛与灰度规则 ----
emit(os.path.join(ATT, "附件05_上线门槛与灰度规则.xlsx"), "上线门槛与灰度",
     "棉朵BloomBaby · 附件05 多目标排序上线门槛与灰度规则（G-01~G-08）· 双12大促窗口",
     ["规则编号", "规则名称", "规则内容/阈值", "处置/说明"],
     G_RULES,
     [9, 14, 100, 18],
     ["口径说明：①G-01~G-04为门槛判定（未达即淘汰）；G-05为决策顺序；G-06~G-08为上线执行规则；②护栏对照=灰度桶vs基线桶同窗口；③回退目标=rank_ctr_v2025.12.05。"])

# ============ deliverable：多目标排序模型v2025.12.12权重寻优与上线方案（5 sheets） ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "样本体检结论"
hdr = ["体检项", "结果", "数值/证据", "判定"]
rows = [
    ["时间切分（S-02）", "训练=2025-11-28~12-02（5天）/验证=12-03~12-04（2天），不重叠；11-08~11-27旧窗口已由v2025.12.05消费不入训练", "附件01窗口列", "通过"],
    ["训练窗口样本量", f"曝光{fmt(T['impr'])}/点击{fmt(T['click'])}/加购{fmt(T['cart'])}/下单{fmt(T['order'])}/GMV ${fmt(T['gmv'])}", f"CTR={ctr_t:.2f}%、加购率={cart_t:.2f}%、CVR={cvr_t:.2f}%", "通过"],
    ["验证窗口样本量", f"曝光{fmt(V['impr'])}/点击{fmt(V['click'])}/加购{fmt(V['cart'])}/下单{fmt(V['order'])}/GMV ${fmt(V['gmv'])}", f"CTR={ctr_v:.2f}%、加购率={cart_v:.2f}%、CVR={cvr_v:.2f}%、RPM={rpm_v:.1f}", "通过"],
    ["标签层级（S-04）", "800条抽样0违规：label_cart/label_order=1⇒label_click=1；order_amount>0⇔label_order=1", "特征日志抽样", "通过"],
    ["GMV标签一致性（S-05）", "40条下单样本order_amount>0且目标=log1p(amount)；760条未下单目标=0", "特征日志抽样", "通过"],
    ["特征缺失（S-07）", "价格带17条(2.1%)/商家层级14条(1.8%)/用户活跃层9条(1.1%)/站点3条(0.4%)，均<5%按'未知'分桶", "特征日志抽样", "通过"],
    ["黑名单特征（S-06）", "0残留（user_id/设备ID/搜索词原文/未来窗行为/商家结算字段均未入列）", "特征日志抽样", "通过"],
    ["体检总判定", "全部通过，可进入训练", "—", "通过"],
]
write_title(ws, "棉朵BloomBaby · 多目标排序模型v2025.12.12权重寻优与上线方案 · 样本体检结论（基准日2025-12-05）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(rows):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [22, 70, 34, 8]); wrap_all(ws, min_row=3)

ws = wb.create_sheet("负采样验算")
hdr = ["验算项", "公式/口径", "结果", "护栏/判定"]
rows = [
    ["未点击样本", "曝光PV-点击PV", f"{fmt(unclicked)}", "—"],
    ["负采样保留（S-03）", f"round(未点击/{K_NEG})", f"{fmt(keep_neg)}", "—"],
    ["采样后训练集规模", "点击全保留+未点击保留", f"{fmt(train_set)}", "≥1,000万：达标"],
    ["点击正样本率", f"点击÷训练集", f"{pos_rate:.2f}%", "—"],
    ["点击正样本（S-08）", "训练窗点击PV", f"{fmt(T['click'])}", "≥500万：达标"],
    ["加购正样本（S-08）", "训练窗加购PV", f"{fmt(T['cart'])}", "≥100万：达标"],
    ["下单正样本（S-08）", "训练窗下单PV", f"{fmt(T['order'])}", "≥40万：达标"],
    ["验证集采样", "S-03：验证集不采样", "保持真实分布", "一致"],
]
write_title(ws, "棉朵BloomBaby · 负采样验算（k=6，四候选统一采样率）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(rows):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [20, 26, 22, 18]); wrap_all(ws, min_row=3)

ws = wb.create_sheet("权重寻优网格")
hdr = ["组合ID", "w_ctr", "w_cvr", "w_gmv", "CTR-AUC", "CVR-AUC", "RPM($/千次曝光)", "综合分(MO-03)", "排名", "入选精评"]
write_title(ws, "棉朵BloomBaby · 权重寻优粗网格16组→Top4精评（综合分降序）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
ws.cell(row=3, column=1, value="C0(基线)")
for j, v in enumerate(["-", "-", "-", C0["ctr_auc"], C0["cvr_auc"], C0["rpm"], 100.00, "—", "线上CTR单目标"], 2):
    ws.cell(row=3, column=j, value=v)
for i, r_ in enumerate(grid_rows):
    gid, wc, wv, wg, ca, cv, rpm, sc, rk, tag = r_
    vals = [gid, wc, wv, wg, ca, cv, rpm, sc, rk, tag]
    for j, v in enumerate(vals, 1):
        ws.cell(row=4 + i, column=j, value=v)
    if rk <= 4:
        ws.cell(row=4 + i, column=8).fill = WARN_FILL
autowidth(ws, [9, 7, 7, 7, 9, 9, 15, 13, 7, 14]); wrap_all(ws, min_row=3)
r = 4 + len(grid_rows) + 1
top4_str = "/".join(f"{r_[0]}({r_[7]})" for r_ in sorted(grid_rows, key=lambda x: x[8])[:4])
ws.cell(row=r, column=1, value=f"结论：综合分Top4={top4_str}进入精评；w_gmv=1.2且w_cvr=1.0组显著占优，w_ctr过高挤压GMV目标、过低则CTR-AUC受损。")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))

ws = wb.create_sheet("离线评估与门槛判定")
hdr = ["候选", "权重组", "综合分", "G-01三目标", "G-02 NDCG@10", "G-03综合分≥102", "G-04工程", "判定"]
rows = [
    ["C0_线上CTR单目标版", "-/-/-", 100.00, "基线", "基线", "基线", "基线", "基线"],
]
vd_text = {
    "W-12": [CAND_NAMES["W-12"], "1.0/1.0/1.2", next(r for r in grid_rows if r[0] == "W-12")[7],
             f"CTR-AUC 0.7821≥{G_CTR}✓/CVR-AUC 0.8098≥{G_CVR}✓/RPM {next(r for r in grid_rows if r[0]=='W-12')[6]}≥{G_RPM}✓",
             f"0.3584≥{G_NDCG}✓", f"{next(r for r in grid_rows if r[0]=='W-12')[7]}≥102✓", "p99 46ms≤50✓/覆盖率96.3%≥95%✓", "全达标→入选"],
    "W-08": [CAND_NAMES["W-08"], "0.8/1.0/1.2", next(r for r in grid_rows if r[0] == "W-08")[7],
             f"CTR-AUC 0.7799≥{G_CTR}✓/CVR-AUC 0.8102≥{G_CVR}✓/RPM {next(r for r in grid_rows if r[0]=='W-08')[6]}≥{G_RPM}✓",
             f"0.3561≥{G_NDCG}✓", f"{next(r for r in grid_rows if r[0]=='W-08')[7]}≥102✓", "p99 45ms≤50✓/覆盖率96.1%≥95%✓", "全达标→次优回退"],
    "W-04": [CAND_NAMES["W-04"], "0.6/1.0/1.2", next(r for r in grid_rows if r[0] == "W-04")[7],
             f"CTR-AUC 0.7771<{G_CTR}✗（降级超限）/CVR-AUC 0.8130✓/RPM {next(r for r in grid_rows if r[0]=='W-04')[6]}✓",
             f"0.3540≥{G_NDCG}✓", f"{next(r for r in grid_rows if r[0]=='W-04')[7]}≥102✓", "p99 44ms≤50✓/覆盖率96.6%✓", "G-01不达标→淘汰"],
    "W-16": [CAND_NAMES["W-16"], "1.2/1.0/1.2", next(r for r in grid_rows if r[0] == "W-16")[7],
             f"CTR-AUC 0.7849≥{G_CTR}✓/CVR-AUC 0.8055≥{G_CVR}✓/RPM {next(r for r in grid_rows if r[0]=='W-16')[6]}≥{G_RPM}✓",
             f"0.3552≥{G_NDCG}✓", f"{next(r for r in grid_rows if r[0]=='W-16')[7]}≥102✓", "p99 52ms>50✗/覆盖率97.0%✓", "G-04不达标→淘汰"],
}
for gid in TOP4:
    rows.append(vd_text[gid])
write_title(ws, "棉朵BloomBaby · 离线评估与门槛判定（G-01~G-05）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(rows):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
    if "淘汰" in str(rows[i][7]):
        ws.cell(row=3 + i, column=8).fill = WARN_FILL
autowidth(ws, [26, 13, 9, 52, 16, 14, 26, 18]); wrap_all(ws, min_row=3)

ws = wb.create_sheet("上线方案")
hdr = ["方案项", "内容", "依据"]
rows = [
    ["入选模型", f"rank_mo_v2025.12.12 = W-12均衡GMV增强版（w_ctr/w_cvr/w_gmv=1.0/1.0/1.2）：综合分{next(r for r in grid_rows if r[0]=='W-12')[7]}为全达标候选最高，三目标全升（CTR-AUC+0.0019/CVR-AUC+0.0137/RPM+9.4%），NDCG@10 0.3584最优，p99 46ms达标", "附件04+G-05"],
    ["回退备选", f"W-08 GMV偏置版（0.8/1.0/1.2）综合分{next(r for r in grid_rows if r[0]=='W-08')[7]}全达标列次优；若W-12灰度异常切W-08复评", "G-05"],
    ["淘汰项", f"W-04（综合分最高{next(r for r in grid_rows if r[0]=='W-04')[7]}但CTR-AUC 0.7771<0.7782降级超限：w_ctr=0.6过低保不住点击质量，GMV/RPM最优亦不得入选）；W-16（CTR-AUC最高0.7849但p99=52ms>50ms工程不达标，高权重推高推理开销）", "G-01/G-04"],
    ["灰度节奏（G-06）", "12-06起5%→12-07 25%→12-08 50%→12-09 100%，每档≥24h；双12预热（12-08）前完成50%档，大促首日（12-10）前全量", "附件05 G-06"],
    ["护栏（G-07）", "灰度桶vs基线桶：CTR≥-2%/CVR≥-3%/RPM≥-3%；新品新店曝光占比≥10%；触线自动回退", "附件05 G-07"],
    ["回退预案（G-08）", "秒级切回rank_ctr_v2025.12.05；上线后14天日报监控CTR/CVR/RPM/NDCG@10/新品曝光占比，异常48h复盘", "附件05 G-08"],
    ["口径说明", "CTR分母=曝光PV、加购率/CVR分母=点击PV、RPM=GMV÷曝光×1000（美元）；综合分=100×(0.30×CTR-AUC/0.7802+0.40×CVR-AUC/0.7961+0.30×RPM/基线RPM)；验证集未采样", "附件02/05"],
]
write_title(ws, "棉朵BloomBaby · 上线方案（入选/回退/灰度/护栏/监控）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(rows):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [18, 95, 14]); wrap_all(ws, min_row=3)
wb.save(os.path.join(DEL, "多目标排序模型v2025.12.12权重寻优与上线方案.xlsx"))

# ============ stats.json（数字自洽证据） ============
stats = dict(
    baseline_date=BASELINE_DATE,
    windows=dict(train="2025-11-28~12-02(5d)", valid="2025-12-03~12-04(2d)",
                 excluded="2025-11-08~11-27已由v2025.12.05消费不入训练"),
    train=dict(impr=T["impr"], click=T["click"], cart=T["cart"], order=T["order"], gmv=T["gmv"],
               ctr=round(ctr_t, 4), cart_rate=round(cart_t, 4), cvr=round(cvr_t, 4)),
    valid=dict(impr=V["impr"], click=V["click"], cart=V["cart"], order=V["order"], gmv=V["gmv"],
               ctr=round(ctr_v, 4), cart_rate=round(cart_v, 4), cvr=round(cvr_v, 4),
               rpm=round(rpm_v, 2)),
    neg_sampling=dict(k=K_NEG, unclicked=unclicked, keep_neg=keep_neg,
                      train_set=train_set, click_pos_rate=round(pos_rate, 4),
                      guardrail=dict(train_set_min=">=10,000,000", click_min=">=5,000,000",
                                     cart_min=">=1,000,000", order_min=">=400,000", all_pass=True)),
    feature_log=dict(n=800, click=400, unclicked=400, cart_in_click=120, order_in_click=40,
                     label_hierarchy_violations=0, missing=miss_stat,
                     missing_rate={k: f"{v}/800={v/8:.2f}%" for k, v in miss_stat.items()},
                     blacklist_residue=0),
    baseline_c0=dict(model=C0["model"], ctr_auc=C0["ctr_auc"], cvr_auc=C0["cvr_auc"],
                     ndcg=C0["ndcg"], rpm=BASE_RPM, logloss=C0["logloss"], p99=C0["p99"], cov=C0["cov"]),
    score_formula="100*(0.30*CTR-AUC/0.7802+0.40*CVR-AUC/0.7961+0.30*RPM/BASE_RPM)",
    grid=[dict(id=r_[0], w=[r_[1], r_[2], r_[3]], ctr_auc=r_[4], cvr_auc=r_[5],
               rpm=r_[6], score=r_[7], rank=r_[8]) for r_ in grid_rows],
    top4=TOP4,
    gates=dict(G_CTR=G_CTR, G_CVR=G_CVR, G_RPM=G_RPM, G_NDCG=G_NDCG,
               G_SCORE=G_SCORE, G_P99=G_P99, G_COV=G_COV),
    eval_detail={gid: dict(EVAL[gid], verdict=VERDICT[gid]["fails"] or "全达标") for gid in TOP4},
    decision=dict(select=SELECT, fallback=FALLBACK, eliminated=ELIM,
                  reason={gid: f"综合分{next(r for r in grid_rows if r[0]==gid)[7]}"
                          + ("全达标候选最高，三目标全升+工程达标" if gid == "W-12"
                             else "全达标列次优回退" if gid == "W-08"
                             else "最高但CTR-AUC 0.7771<0.7782降级超限淘汰" if gid == "W-04"
                             else "CTR-AUC最高0.7849但p99=52ms>50ms工程不达标淘汰")
                          for gid in TOP4}),
    grayscale="12-06 5%→12-07 25%→12-08 50%→12-09 100%，每档≥24h；大促首日12-10前全量",
    guardrail="CTR≥-2%/CVR≥-3%/RPM≥-3%/新品新店曝光占比≥10%；回退=rank_ctr_v2025.12.05；监控14天",
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

# ============ stdout 关键数字（spec 填写依据） ============
print("=== 关键数字 ===")
print("train:", {k: (fmt(v) if isinstance(v, (int, float)) else v) for k, v in T.items()})
print(f"train CTR={ctr_t:.2f}% 加购率={cart_t:.2f}% CVR={cvr_t:.2f}%")
print("valid:", {k: (fmt(v) if isinstance(v, (int, float)) else v) for k, v in V.items()})
print(f"valid CTR={ctr_v:.2f}% 加购率={cart_v:.2f}% CVR={cvr_v:.2f}% RPM={rpm_v:.1f} BASE_RPM={BASE_RPM}")
print(f"未点击={fmt(unclicked)} k={K_NEG} 保留={fmt(keep_neg)} 训练集={fmt(train_set)} 正样本率={pos_rate:.2f}%")
print(f"门槛: G_CTR={G_CTR} G_CVR={G_CVR} G_RPM={G_RPM} G_NDCG={G_NDCG}")
print("grid top6:", [(r_[0], r_[7], r_[8]) for r_ in sorted(grid_rows, key=lambda x: x[8])[:6]])
for gid in TOP4:
    row = next(r for r in grid_rows if r[0] == gid)
    print(f"  {gid} {CAND_NAMES[gid]}: score={row[7]} ctr={row[4]} cvr={row[5]} rpm={row[6]} ndcg={EVAL[gid]['ndcg']} p99={EVAL[gid]['p99']} cov={EVAL[gid]['cov']} -> {'全达标' if VERDICT[gid]['allpass'] else VERDICT[gid]['fails']}")
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
